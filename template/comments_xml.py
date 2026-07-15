"""Adds a word/comments.xml part (+ its content-type and relationship
registrations) to an already-saved .docx, as a zip-level post-processing
step -- python-docx has no native model for the comments part, so this
manipulates the OOXML package directly instead of fighting python-docx's
internals for an unsupported feature.

Called once by template/build_template.py after document.save(), to bake a
fixed set of lawyer-review comment bodies into template/tikanon_master.docx.
The comment ranges/references that point at these bodies are inserted at
template-authoring time too (see edit_helpers.py's
append_comment_range_start / prepend_comment_range_end /
wrap_inline_conditional_comment) -- docxtpl's render pass then includes or
drops each comment's start/end/reference markers along with whatever
Jinja condition already gates that clause, so no runtime code is needed to
decide which comments appear in a given generated document.
"""
import zipfile

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
PR_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

COMMENTS_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
COMMENTS_RELATIONSHIP_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"

# Fixed authoring-time timestamp -- these comments are baked into the master
# template once; there is no per-generation "now" to stamp them with.
COMMENT_DATE = "2026-01-01T00:00:00Z"
COMMENT_AUTHOR = "מחולל התקנון"
COMMENT_INITIALS = "מ״ת"


def _build_comments_xml(comments):
    root = etree.Element(f"{{{W_NS}}}comments", nsmap={"w": W_NS})
    for c in comments:
        comment_el = etree.SubElement(root, f"{{{W_NS}}}comment")
        comment_el.set(f"{{{W_NS}}}id", str(c["id"]))
        comment_el.set(f"{{{W_NS}}}author", c.get("author", COMMENT_AUTHOR))
        comment_el.set(f"{{{W_NS}}}initials", c.get("initials", COMMENT_INITIALS))
        comment_el.set(f"{{{W_NS}}}date", c.get("date", COMMENT_DATE))
        p_el = etree.SubElement(comment_el, f"{{{W_NS}}}p")
        r_el = etree.SubElement(p_el, f"{{{W_NS}}}r")
        t_el = etree.SubElement(r_el, f"{{{W_NS}}}t")
        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t_el.text = c["text"]
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _add_content_type_override(xml_bytes):
    root = etree.fromstring(xml_bytes)
    for override in root.findall(f"{{{CT_NS}}}Override"):
        if override.get("PartName") == "/word/comments.xml":
            return xml_bytes  # already registered
    override = etree.SubElement(root, f"{{{CT_NS}}}Override")
    override.set("PartName", "/word/comments.xml")
    override.set("ContentType", COMMENTS_CONTENT_TYPE)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _add_relationship(xml_bytes):
    root = etree.fromstring(xml_bytes)
    existing_ids = {rel.get("Id") for rel in root.findall(f"{{{PR_NS}}}Relationship")}
    for rel in root.findall(f"{{{PR_NS}}}Relationship"):
        if rel.get("Type") == COMMENTS_RELATIONSHIP_TYPE:
            return xml_bytes  # already registered
    n = 1
    while f"rId{n}" in existing_ids:
        n += 1
    rel = etree.SubElement(root, f"{{{PR_NS}}}Relationship")
    rel.set("Id", f"rId{n}")
    rel.set("Type", COMMENTS_RELATIONSHIP_TYPE)
    rel.set("Target", "comments.xml")
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def write_comments_part(docx_path, comments):
    """Rewrites the .docx at `docx_path` in place, adding word/comments.xml
    (built from `comments`, a list of {"id", "text", "author"?, "initials"?,
    "date"?} dicts) plus its content-type override and document relationship.
    """
    with zipfile.ZipFile(docx_path, "r") as zin:
        entries = {info.filename: zin.read(info.filename) for info in zin.infolist()}

    entries["word/comments.xml"] = _build_comments_xml(comments)
    entries["[Content_Types].xml"] = _add_content_type_override(entries["[Content_Types].xml"])
    entries["word/_rels/document.xml.rels"] = _add_relationship(entries["word/_rels/document.xml.rels"])

    with zipfile.ZipFile(docx_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)
