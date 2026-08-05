"""Turn internal clause references into clickable Word hyperlinks.

The body text carries ~34 references to its own clauses ("תקנה 1",
"תקנה 6.1.4", "תקנות 26"). The source document's cover-page notes told the
lawyer editing the master that these are plain text, not real Word links, and
must be renumbered by hand. This module makes them real links instead.

Why plain hyperlinks and not REF fields
--------------------------------------
A `w:hyperlink w:anchor` jump needs nothing recalculated when the document is
opened, whereas REF fields render as an error until Word updates them and would
have to be paired with a numbering scheme Word itself maintains. Since the
reference *text* is fixed at generation time either way, an anchor is all that
is needed to make it navigable.

Distinguishing internal references from statute citations
---------------------------------------------------------
This is the hazard docs/architecture.md section 2 warned about: clause digits
look like percentages, day counts, and Companies-Law section numbers. In this
document the distinction turns out to be lexical and clean:

  * internal clause references always use תקנה / תקנות  (34 occurrences)
  * Companies-Law citations always use סעיף / סעיפים      (5 occurrences,
    e.g. "סעיפים 255 ו-268", left untouched)

so the matcher keys on תקנה/תקנות and never touches סעיף. Bare numbers with no
such preceding word are never linked.

Resolving targets
-----------------
A clause's number is literal typed text for some clauses and Word list
auto-numbering for others (see clause_numbers.py), so the index is built from
both: literal leading numbers scraped from paragraph text, plus the numbers
computed by replaying the list counters. Only fully-qualified dotted numbers
are indexed -- bare sibling counters like "1)" or "(א)" repeat throughout the
document and could not identify a target unambiguously.
"""
import re

from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

from clause_numbers import paragraph_numbering, resolve_all
from edit_helpers import split_out_span

# A clause number worth indexing: "6", "6.1", "24.10", optional trailing dot.
FULL_NUMBER_RE = re.compile(r"^\d+(?:\.\d+)*\.?$")
# Literal leading clause number in a paragraph's own text.
LEADING_NUMBER_RE = re.compile(r"^[\s\t]*(\d+(?:\.\d+)*)\.?[\s\t]")
# An internal reference: תקנה/תקנות followed by a dotted number.
REFERENCE_RE = re.compile(r"(תקנ(?:ה|ות))(\s+)(\d+(?:\.\d+)*)")

BOOKMARK_PREFIX = "clause_"


def _normalize(number):
    return number.rstrip(".")


def _is_toc(paragraph):
    return paragraph.style.name.startswith("Table of contents")


_BLOCK_OPEN_RE = re.compile(r"\{%-?\s*(?:if|for)\b")
_BLOCK_CLOSE_RE = re.compile(r"\{%-?\s*(?:endif|endfor)\b")


def conditional_depth_by_paragraph(document):
    """{id(paragraph): Jinja block depth at that paragraph's start}.

    A clause sitting at depth 0 renders in every generated document; one
    nested inside an {% if %} may be dropped. Only depth-0 clauses are safe
    link targets -- a bookmark inside a dropped block disappears with it,
    leaving a hyperlink that silently jumps nowhere, which is worse in a legal
    document than leaving the reference as plain text.

    Inline "{% if %}...{% endif %}" pairs inside one paragraph net to zero, so
    they correctly don't affect the depth of anything after them.
    """
    # Keyed by the underlying XML element, not the Paragraph wrapper:
    # document.paragraphs builds fresh wrapper objects on every access, so
    # id(paragraph) is not stable across calls -- only id(paragraph._p) is.
    depths = {}
    depth = 0
    for paragraph in document.paragraphs:
        depths[id(paragraph._p)] = depth
        text = paragraph.text
        depth += len(_BLOCK_OPEN_RE.findall(text)) - len(_BLOCK_CLOSE_RE.findall(text))
        depth = max(depth, 0)
    return depths


def build_clause_index(document, numbering_root):
    """{normalized_number: paragraph} for every identifiable clause.

    Literal numbers win over computed ones when both point somewhere, since a
    literal number is what the document actually displays.
    """
    index = {}

    for paragraph, number, path in resolve_all(document, numbering_root, with_paths=True):
        if _is_toc(paragraph):
            continue
        # Index both what the clause displays and where it sits in the
        # hierarchy -- chapter 6's sub-items display as "4)" but the body text
        # refers to them as "תקנה 6.1.4".
        for candidate in (number, path):
            if candidate and FULL_NUMBER_RE.match(candidate):
                index.setdefault(_normalize(candidate), paragraph)

    for paragraph in document.paragraphs:
        if _is_toc(paragraph) or paragraph_numbering(paragraph):
            continue
        match = LEADING_NUMBER_RE.match(paragraph.text)
        if match:
            index[_normalize(match.group(1))] = paragraph

    return index


def add_bookmarks(index, first_id=1000):
    """Wraps each indexed clause paragraph in a bookmark so references can
    anchor to it. Bookmarks attach to the paragraph, not to the number text,
    so they stay valid regardless of how the number is rendered.
    """
    names = {}
    bookmark_id = first_id
    for number, paragraph in sorted(index.items()):
        name = BOOKMARK_PREFIX + number.replace(".", "_")
        start = parse_xml(
            f'<w:bookmarkStart {nsdecls("w")} w:id="{bookmark_id}" w:name="{name}"/>'
        )
        end = parse_xml(f'<w:bookmarkEnd {nsdecls("w")} w:id="{bookmark_id}"/>')
        pPr = paragraph._p.find(qn("w:pPr"))
        if pPr is not None:
            pPr.addnext(start)
        else:
            paragraph._p.insert(0, start)
        paragraph._p.append(end)
        names[number] = name
        bookmark_id += 1
    return names


def _hyperlink_element(anchor, text, donor_run):
    """A <w:hyperlink> wrapping one run, carrying the donor run's formatting
    plus the Hyperlink character style so it reads as a link.
    """
    link = parse_xml(f'<w:hyperlink {nsdecls("w")} w:anchor="{anchor}"/>')
    run = parse_xml(f'<w:r {nsdecls("w")}><w:t xml:space="preserve"></w:t></w:r>')

    rPr = parse_xml(
        f'<w:rPr {nsdecls("w")}><w:rStyle w:val="Hyperlink"/></w:rPr>'
    )
    donor_rPr = donor_run._r.find(qn("w:rPr")) if donor_run is not None else None
    if donor_rPr is not None:
        import copy

        for child in donor_rPr:
            # Keep the donor's font/size/direction, but don't re-apply its
            # colour or underline -- the Hyperlink style supplies those.
            if child.tag in (qn("w:color"), qn("w:u"), qn("w:rStyle")):
                continue
            rPr.append(copy.deepcopy(child))
    run.insert(0, rPr)
    run.find(qn("w:t")).text = text
    link.append(run)
    return link


def link_references(document, bookmark_names, conditional_targets=()):
    """Rewrites every internal clause reference so its number is a hyperlink.

    Returns (linked, unresolved) where unresolved lists (number, context)
    for references with no indexed target -- these are reported rather than
    silently emitted as dead links.
    """
    linked = 0
    unresolved = []

    for paragraph in document.paragraphs:
        if _is_toc(paragraph) or "תקנ" not in paragraph.text:
            continue
        # Match on the paragraph's combined text (Word routinely splits a
        # "תקנה 6.1" phrase across runs), then isolate each number into its own
        # run so it can be wrapped. Rightmost first, so earlier offsets stay
        # valid as the run structure changes underneath.
        matches = list(REFERENCE_RE.finditer(paragraph.text))
        for m in reversed(matches):
            number = _normalize(m.group(3))
            anchor = bookmark_names.get(number)
            if anchor is None:
                unresolved.append((m.group(3), paragraph.text[:70]))
                continue
            run = split_out_span(paragraph, m.start(3), m.end(3))
            link = _hyperlink_element(anchor, run.text, run)
            run._r.addprevious(link)
            run._r.getparent().remove(run._r)
            linked += 1

    return linked, unresolved


def apply(document, numbering_root):
    """Builds the index, bookmarks the clauses, links the references.

    Returns (index_size, linked, unresolved, conditional) where `conditional`
    lists references left as plain text because their target clause is inside
    a conditional block and might not be present in a given document.
    """
    index = build_clause_index(document, numbering_root)
    depths = conditional_depth_by_paragraph(document)

    unconditional = {n: p for n, p in index.items() if depths.get(id(p._p), 0) == 0}
    conditional_targets = {n for n in index if n not in unconditional}

    names = add_bookmarks(unconditional)
    linked, unresolved = link_references(document, names, conditional_targets)
    conditional = [item for item in unresolved if item[0].rstrip(".") in conditional_targets]
    missing = [item for item in unresolved if item[0].rstrip(".") not in conditional_targets]
    return len(index), linked, missing, conditional
