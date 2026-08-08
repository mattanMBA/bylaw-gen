"""Cover page and footer edits.

These are the two places the rest of the template pipeline can't reach:

- The cover title and the drafting-notes block live inside DrawingML
  textboxes (`w:txbxContent`), which are not part of `document.paragraphs`,
  so neither the chapter-tagging functions nor
  `strip_brackets_and_blanks_everywhere` ever touched them -- which is why a
  generated document still showed "התקנון של ________ בע\"מ" with raw
  underscores instead of the company name.
- The footers are separate package parts (`word/footer1.xml`,
  `word/footer2.xml`), likewise outside the body sweep, so their
  "התקנון של [להשלים] בע\"מ" placeholder survived too.

Each textbox appears TWICE in the XML: Word wraps shapes in
`mc:AlternateContent` with a `mc:Choice` (modern DrawingML) and an
`mc:Fallback` (legacy VML) copy of the same content. Word renders whichever
it understands, so both copies must be edited identically or the visible
result depends on the reader's Word version.
"""
from docx.oxml.ns import qn

W = qn("w:t").rsplit("}", 1)[0] + "}"  # "{...wordprocessingml/2006/main}"

CREDIT_LINE = "נוצר באמצעות מחולל התקנונים של מרכז אוחיון"


def _paragraph_text(p):
    return "".join(t.text or "" for t in p.iter(qn("w:t")))


def _set_paragraph_text(p, new_text):
    """Collapse a paragraph to a single w:t carrying new_text, keeping the
    first run (and therefore its formatting) and emptying the rest.
    """
    t_elements = list(p.iter(qn("w:t")))
    if not t_elements:
        return False
    t_elements[0].text = new_text
    t_elements[0].set(
        "{http://www.w3.org/XML/1998/namespace}space", "preserve"
    )
    for t in t_elements[1:]:
        t.text = ""
    return True


def _replace_in_paragraph_texts(p, old, new):
    """Replace `old` with `new` across a paragraph whose text may be split
    over several w:t elements, by rewriting the concatenation into the first
    one. Returns True if a replacement happened.
    """
    full = _paragraph_text(p)
    if old not in full:
        return False
    return _set_paragraph_text(p, full.replace(old, new))


def tag_cover_and_notes(document):
    """Puts the company name in the cover title and replaces the 8-point
    drafting-notes block with a single generator credit line.

    Returns (titles_tagged, notes_blocks_replaced) so the caller can assert
    both copies of each textbox were actually found.
    """
    titles = 0
    notes = 0

    for txbx in document.element.body.iter(qn("w:txbxContent")):
        paragraphs = list(txbx.iter(qn("w:p")))
        if not paragraphs:
            continue
        first = _paragraph_text(paragraphs[0])

        if "התקנון של" in first and "________" in first:
            if _replace_in_paragraph_texts(paragraphs[0], "________", "{{ company_name }}"):
                titles += 1
            continue

        if "הערות לתשומת לב" in first:
            # Collapse the whole notes block to one credit line: keep the
            # first paragraph (so the textbox keeps its styling) and drop the
            # rest. The notes were drafting guidance for a lawyer editing the
            # master by hand -- meaningless in a generated document, and one
            # of them (references are not real Word links, update them
            # manually) is now actively wrong since cross-references are
            # emitted as real hyperlinks.
            _set_paragraph_text(paragraphs[0], CREDIT_LINE)
            for extra in paragraphs[1:]:
                extra.getparent().remove(extra)
            notes += 1

    return titles, notes


def tag_footers(document):
    """Replaces the "[להשלים]" placeholder in every footer with the company
    name. Walks all footer variants (default / first page / even page) of
    every section, since the document uses more than one.

    Returns the number of footer paragraphs edited.
    """
    edited = 0
    seen = set()
    for section in document.sections:
        for footer in (section.footer, section.first_page_footer, section.even_page_footer):
            if footer is None or id(footer._element) in seen:
                continue
            seen.add(id(footer._element))
            for p in footer._element.iter(qn("w:p")):
                if _replace_in_paragraph_texts(p, "[להשלים]", "{{ company_name }}"):
                    edited += 1
    return edited
