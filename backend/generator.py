"""Core rendering logic: validated answers -> a generated .docx.

STATUS: works against the current proof-of-concept slice of
template/takanon_master.docx (chapter 2, part of chapter 4, chapter 44).
Most of the ~130 schema questions don't have a corresponding template tag
yet -- see template/build_template.py's module docstring for what's tagged
so far. Passing the full resolved-answers dict as the render context is
harmless for untagged variables (docxtpl/Jinja simply never references
them), so this function does not need to change as more chapters get
tagged; it already resolves *every* schema answer into the context.

No HTTP layer here yet (that's Phase 3, per docs/architecture.md section 5)
-- this is the piece Phase 3's app.py will wrap.
"""
import os

from docxtpl import DocxTemplate

from schema_loader import load_schema
from validators import resolve_answers

DEFAULT_TEMPLATE_PATH = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "..", "template", "takanon_master.docx"
)


def generate(raw_answers, template_path=None, output_path=None):
    """Validates raw_answers against the schema, renders the docx template,
    and saves it to output_path (or returns the DocxTemplate for the caller
    to save). Raises validators.ValidationError if the answers don't pass.
    """
    schema = load_schema()
    resolved = resolve_answers(schema, raw_answers)

    doc = DocxTemplate(template_path or DEFAULT_TEMPLATE_PATH)
    doc.render(resolved)

    if output_path:
        doc.save(output_path)
    return doc
