# Architecture — Bylaws Questionnaire Generator

The confirmed design decisions behind the implementation, and why each was made. This is the working reference: read it instead of re-deriving the architecture from the code. For deploying and embedding the result in an existing site, see [INTEGRATION.md](INTEGRATION.md).

## 1. Templating engine: docxtpl

The source document is flat body-text (only 2/679 paragraphs use a real Heading style; no content controls in the substantive text; chapter numbers are literal typed characters). docxtpl (Jinja2 tags typed as plain text directly into the .docx) matches this authoring style closely and lets the lawyer keep editing the template directly in Word — no new Word features (content controls, Developer tab) to learn.

Mechanism per recon category:
- **(a) alternatives** → `{% if answer == "x" %}...{% elif answer == "y" %}...{% endif %}`.
- **(b) blanks** → plain `{{ variable }}`; the founders' signature table uses docxtpl's row-cloning tag (`{%tr for founder in founders %}...{%tr endfor %}`) for a dynamic row count.
- **(c) optional whole chapters/clauses** → `{% if flag %}<full text>{% else %}<chapter heading> — לא נדרש{% endif %}` (see numbering strategy below).
- **(d) warnings/notes** → shown in the questionnaire UI (see section 3); a `warning_he` question additionally gets a real Word review comment baked into the master template at its clause's location (also section 3) — a `type: note` item with no matching schema question stays UI-only, since there's no answer to gate a comment on.
- **(e) sunk numeric defaults** → ordinary `{{ variable }}` with a schema default, once bracket-tagged.

Two risks to watch during template authoring:
1. **Run-splitting** — Word's autocorrect can silently split a `{{ tag }}` across XML runs, breaking Jinja parsing. `template/template_lint.py` checks every tag renders as a clean, matched token after each edit.
2. docxtpl output is fully "flat" (no live fields) — nothing to recalculate on delivery, which is part of why the numbering strategy below works cleanly.

## 2. Section numbering / internal cross-references: keep numbering fixed

No REF/PAGEREF fields and no heading-style-based numbering exist in the source (confirmed by XML inspection). Renumbering would require reworking all 44 chapters' numbering AND rewriting internal cross-references, with real risk of corrupting a legal document (chapter-reference digits are indistinguishable from percentages/day-counts/law-section-citations via naive text scanning).

**Decision: chapter/section numbers never change.** An omitted optional chapter/clause renders as its original heading number followed by "— לא נדרש" (not applicable) instead of being deleted. This means every internal cross-reference in the document (the ~20+ genuine internal decimal references like "סעיפים 9.1-9.3", plus the ~106 "לעיל/להלן" mentions) stays correct regardless of which options the user picked, with zero renumbering engineering needed.

### Correction: numbering is only *partly* literal

The claim above that all numbering is literal typed text is **wrong**, and the guarantee it implies does not fully hold. There are indeed no REF fields and no heading-style numbering, but **106 paragraphs carry `w:numPr`, i.e. Word *list* auto-numbering**, which recomputes itself from the paragraphs actually present. Measured across five randomized answer sets, **6 of 23 numbered lists come out at different lengths**, so an auto-numbered clause's displayed number can differ between two generated documents — and the literal reference text in the body ("תקנה 24.12") then names a number that no longer matches the clause it points at.

The source document's own cover-page notes flagged exactly this hazard for a human editing the master by hand: references are not real Word links, so they must be updated manually whenever a clause is added or removed.

Two consequences, handled differently:

- **Cross-reference links are restricted to unconditional clauses.** `template/cross_references.py` only links a reference whose target sits at Jinja block depth 0, i.e. a clause present in *every* generated document. References into optional clauses stay plain text, because a bookmark inside a dropped `{% if %}` block disappears with it and the link would silently jump nowhere — worse than plain text in a legal document. The build prints which references were skipped for this reason.
- **Freezing the auto-numbering is the real fix, and is not yet applied.** `template/clause_numbers.py` implements the resolver (replaying the list counters to compute each paragraph's number, plus a `logical_path` for cases where `lvlText` omits the parent path — chapter 6's sub-items display as "4)" but the body refers to them as "תקנה 6.1.4") and it is used read-only to build the clause index. Writing those numbers in as literal text and stripping `numPr` would restore the guarantee, but list indentation is inherited from the numbering definition, so stripping `numPr` also un-indents every list item; that needs the level's `w:ind` copied onto the paragraph and a visual check in Word before it can land.

Separately, the resolver surfaced **four pre-existing dangling references in the source document**: chapters 29 and 30 refer to תקנה 28.2, 28.3 and 28.5, but chapter 28 has only 28.1 — in the original source too, not as a result of templating. These are reported by the build and left as plain text.

## 3. Legal references, warnings, and notes

`legal_ref` and `help_he` stay UI-only, as originally decided: metadata for the **questionnaire only** (help text / tooltips), never part of the docxtpl render context. The render context Python builds and passes to docxtpl still contains only actual clause text/values (booleans, selected wording variants, filled-in numbers/names) — no explanatory prose, no law citations. Category-(d) "cannot be changed" items with no matching schema question (`type: note`, `warning_only: true`, e.g. `special_company_notice`) are recorded in the schema purely so the questionnaire can display them as context; they never reach the generator either.

**`warning_he` is the one exception, revised from the original all-UI-only design:** the goal is to let the user answer the whole questionnaire in one pass without stopping at every legally-sensitive question, then hand the finished .docx to a lawyer with every flagged clause already marked for review — rather than interrupting the flow to say "ask a lawyer" in the UI only. So in addition to being shown in the questionnaire (`FormRenderer.php`), each `warning_he` question also gets a **real Word review comment** (the kind that shows up in Word's Review pane, using the same `warning_he` text as the comment body) attached directly to its clause in the generated docx — precisely when that clause's answer triggers the concern (e.g. free text was actually entered, or a risk-carrying option was chosen), never when the clause doesn't apply.

Mechanically, this is baked into `template/takanon_master.docx` once, at template-authoring time, not at generation time:
- `template/comments_xml.py` adds a `word/comments.xml` part (with one fixed-text `<w:comment>` per flagged question, id/author/date baked in) plus its content-type override and document relationship, via a zip-level post-processing step after `document.save()` — python-docx has no native model for comments, so this manipulates the OOXML package directly rather than fighting its internals for an unsupported feature. This part survives docxtpl's later render+save cycle because python-docx generically preserves package parts/relationships it doesn't have a specific model for.
- `template/edit_helpers.py` (`append_comment_range_start` / `prepend_comment_range_end` / `wrap_inline_conditional_comment`) splices the matching `<w:commentRangeStart>` / `<w:commentRangeEnd>` + `<w:commentReference>` XML directly inside the *same* `{% if %}...{% endif %}` text span already gating that clause. docxtpl renders by flattening the whole `document.xml` into one string and running it through Jinja2 — Jinja has no notion of XML structure, it just keeps or drops everything textually between a `{% if %}` and its `{% endif %}` — so placing raw (non-Jinja) comment-range XML inside that span makes docxtpl include or omit the comment exactly when the surrounding clause itself is included or omitted. No runtime Python code decides this at generation time; `generator.py` is unchanged.
- `template/build_template.py`'s `LAWYER_REVIEW_QUESTIONS` list registers which questions get a comment and fixes each one's numeric id; `backend/tests/test_generate.py`'s `assert_lawyer_review_comments()` renders the defaults and maximally-alternate fixtures and asserts the exact set of comment ids present in each, so a future template edit that accidentally drops a comment (or gates it on the wrong condition) fails the regression check.
- All 25 `warning_he` questions are covered. (`additional_share_class_rights` and `additional_annual_meeting_topics` initially had no template anchor at all — their answers weren't rendered into the docx in any form — and were wired up as a follow-up so they could be flagged too.)

`backend/tests/generate_samples.py` complements the regression test: it renders N randomized-but-internally-consistent sample documents (walking the schema and randomly answering only the questions applicable given prior answers) alongside a readable report of the answers used and comments produced, for eyeballing real output. It auto-picks a seed whose samples collectively exercise all 25 comments, and cross-checks each rendered document against an independently-written trigger spec (`expected_comment_qids`) — that spec has to encode the *enclosing* conditionals too, not just each answer, since some comments are nested inside another block (the clawback comments inside `authority_delegation_clause_included`, the CEO ones inside `ceo_appointed`) and two trigger on an answer being false/opted-out rather than filled in.

## 3a. Front matter: cover page and footers

The cover title, the drafting-notes block, and the page footers are the three places the rest of the pipeline cannot reach. The first two live inside DrawingML textboxes (`w:txbxContent`), which are not part of `document.paragraphs`; the footers are separate package parts (`word/footer1.xml`, `word/footer2.xml`). Neither the chapter-tagging functions nor `strip_brackets_and_blanks_everywhere` ever traversed them, which is why generated documents kept showing `התקנון של ________ בע"מ` on the cover and `[להשלים]` in the footer.

`template/front_matter.py` handles them: company name into the cover title and both footers, and the 8-point "הערות לתשומת לב ולשימוש נכון" drafting-guidance block replaced with a single credit line (`נוצר באמצעות מחולל התקנונים של מרכז אוחיון`) — those notes were instructions for a lawyer editing the master by hand, meaningless in a generated document, and one of them (references are not real Word links, update them manually) is now actively wrong.

Each textbox exists **twice** in the XML: Word wraps shapes in `mc:AlternateContent` with a `mc:Choice` (DrawingML) and an `mc:Fallback` (legacy VML) copy of the same content, and renders whichever it understands. Both copies must be edited or the visible result depends on the reader's Word version — the build asserts it found two of each.

## 3b. Formatting of injected text

Most operative text is injected by replacing a drafting-note bracket in place, which reuses the run that held the note — and in the source those notes are styled blue (`1F4E79`) and often bold, so a user's own answer rendered blue and bold instead of as body text. Paragraphs created from scratch via `insert_paragraph_before(..., style="Normal")` have the opposite problem: no explicit font at all, so they fall back to the document default rather than the body's David 12pt.

`edit_helpers.normalize_tag_runs` fixes both, keying off a property only our own runs have: containing a Jinja tag. It clears colour and bold (including `w:bCs`, the complex-script bold Hebrew actually uses) and ensures an explicit font/size taken from a tag-free sibling run in the same paragraph. Genuinely-bold source text — defined terms like `"המניות"`, `"החלטה ברוב רגיל"` — never contains a tag and is left untouched. It must run after all chapter tagging.

## 3c. Final presentation pass: drafting scaffolding, fonts, page breaks

The source is a *master* for a lawyer to edit by hand, and its (now-removed) cover notes documented three kinds of scaffolding that are meaningless in a generated document: mandatory clauses have **red headings** (`800E37`, `AA1248`), Companies-Law references are **blue** (`1F4E79`), and clauses offering more than one wording are marked with a **yellow highlighter**. The bracket *text* is stripped by `strip_brackets_and_blanks_everywhere`, but the styling survived on the punctuation left behind, and the red headings and yellow highlights survived entirely. The source also carries 19 manual page breaks sized for the full master's pagination, which land arbitrarily once optional chapters are gated out.

`template/polish.py` runs last and handles all of it:

- **Page breaks** — removes all but the first, which separates the front matter (title page, TOC, gender note) from chapter 1 and is independent of how long any chapter ends up.
- **Colour and highlighting** — cleared throughout the body, leaving text at Word's automatic colour.
- **Font uniformity** — the decisive detail is `w:cs`/`w:szCs`. Hebrew is complex-script text, so a run with `ascii="David"` and no `cs` renders Hebrew in the *theme fallback* font, and one with `sz` but no `szCs` ignores the size — a visible font change with nothing in Word's UI to explain it. 19 runs had exactly that. The pass mirrors `ascii`→`cs` and `sz`→`szCs`, and scales anything below body size up to 12pt (the proxy-appointment form was set at 11pt). Sizes *above* body size are left alone: uniform font means one typeface and one body size, not a flattened heading hierarchy.

Two traversal details matter, both learned by getting them wrong first:

- The walk goes over the **body XML tree**, not `document.paragraphs` — the latter sees neither table cells nor the `w:sdt` content control wrapping the table of contents, so a page break inside the TOC block was missed.
- Highlighting can sit on a **paragraph mark** (`w:pPr/w:rPr`) rather than any run. Clause 6.9's yellow highlight lived there, which is why the whole line rendered highlighted while every run reported no highlight.

Textbox content (`w:txbxContent`) is deliberately skipped throughout: the cover banner is white text on a dark shape, and clearing its colour would make the title invisible.

## 3d. Table of contents: Word's own TOC field

The document already contained a real `TOC \o "1-3" \h \z` field — it was never static text. Two things stopped it working, both fixed in `polish.py`:

- **No outline levels.** None of the 44 chapter headings carried `w:outlineLvl` or a Heading style; they are ordinary body-text paragraphs. So refreshing the field would have found nothing and *emptied* the table of contents, which is why it only ever showed a stale cached result. `mark_chapter_outline_levels` sets `w:outlineLvl = 0` on each chapter heading directly, rather than restyling to Heading 1, so the headings keep their existing appearance.
- **Fields were never refreshed.** `configure_toc_field` retargets the field to `\o "1-1"` (chapter level only — chapter headings always render, even when their clauses are gated out, per section 2), marks the field `w:dirty`, and `enable_field_update_on_open` adds `w:updateFields` to `settings.xml`. Word then rebuilds the TOC on open with correct page numbers and working hyperlinks for whatever that document actually contains. The existing entries stay as the field's cached result, so it still reads sensibly before any refresh.

This is why the TOC needs no generation-time bookmark bookkeeping of its own, unlike the body cross-references in section 2 — Word maintains it.

## 3e. Chapter layout

`layout_chapters` replaces the source's ad-hoc chapter separation (a variable number of empty paragraphs plus manual page breaks, sized for the full master's pagination) with real paragraph spacing: `w:spacing before=480` (24pt = two blank lines at 12pt) on every chapter heading, and the 43 stray empty paragraphs removed. The gap between chapters is now identical regardless of what was gated out.

Chapter 1 gets `w:pageBreakBefore` rather than a `<w:br>` run, so it can't drift away from its heading. The same applies to the "תוכן העניינים" heading via `page_break_before_body` — necessary because the cover title and credit line are *floating* textboxes, which don't push content down: the cover only had a page to itself because of a manual page break inside its block, so once all manual breaks are gone that separation has to be stated explicitly or the TOC renders on top of the cover banner.

`w:contextualSpacing` is cleared on chapter headings as well; on a list paragraph it tells Word to ignore before/after spacing between items of the same list, which would silently defeat the spacing above.

`remove_punctuation_only_paragraphs` deletes lines whose entire content is stray punctuation — leftovers from the bracket sweep, where removing a drafting note that ended a sentence left its trailing "." behind as its own paragraph. Paragraphs carrying a Jinja tag, bookmark or comment marker are skipped, so this can't break a conditional block or orphan a lawyer-review comment.

## 4. Question schema: YAML source → compiled JSON

- `schema/source/*.yaml` — one file per chapter/group, hand-maintained, written incrementally during Phase 1.
- `schema/build_schema.py` — compiles all YAML files into a single `schema/schema.json` (generated artifact, not hand-edited).
- Both PHP (generic form rendering) and Python (rendering + validation) consume only `schema.json`. PHP never parses YAML (no guaranteed YAML package on arbitrary third-party hosting).

Per-entry fields:
```yaml
id: string                      # stable machine key, e.g. "ceo_appointed"
category: a|b|c|d|e              # recon taxonomy
chapter: "14"                    # for grouping/ordering in the wizard
order: 140                       # sort key
global: true|false                # true = reused across many chapters (e.g. par-value, ceo_appointed, default majority)
type: boolean|select|multiselect|text|number|note|repeater
                                 # `repeater`: a dynamic list of rows (e.g. the founders' signature
                                 # table), each row having its own `fields: [{id, type, label_he}, ...]`
                                 # sub-schema; renders via docxtpl's row-cloning tag.
                                 # `note`: UI-only informational text, never a real question
                                 # (`warning_only: true`), never sent to the generator.
label_he: "..."                   # question text (UI only)
help_he: "..."                    # explanatory text (UI only, never in docx)
legal_ref: "סעיף 18 לחוק"          # optional, UI-only footnote/tooltip
options: [{ value, label_he }]    # for select/multiselect
default: ...
required: true|false
depends_on: [{ field, op: eq|neq|in|not_in|contains|not_contains, value }]   # closed grammar only — no arbitrary expressions
                                 # eq/neq/in/not_in compare a single-value field (select/boolean/number/text)
                                 # against value (or a list of allowed values for in/not_in).
                                 # contains/not_contains test membership of `value` inside a multiselect field's array.
affects: ["<docxtpl variable/anchor name>"]             # what this answer controls in the render context
warning_only: true|false          # true = category (d) notice, never sent to the generator
```

`depends_on` uses a small closed grammar (`eq`/`neq`/`in`/`not_in`/`contains`/`not_contains`) so it can be evaluated identically by two independent implementations: PHP/JS in the wizard (live show/hide) and Python at generation time (the authoritative check — always re-run server-side so a tampered/incomplete client payload can't smuggle an answer into a question that should have been hidden).

**Global settings to define first** (Phase 1 starts here since later questions depend on them):
1. `share_capital_par_value` (ch.4) — affects ch. 5, 11, 36.
2. `ceo_appointed` (ch.14) — affects ch. 24, 26, 28, 33.
3. `default_majority` (ch.23.2) — the blanket default voting threshold referenced implicitly throughout.
4. `capital_change_majority` (ch.6 opening).

## 5. PHP ↔ Python integration: local HTTP service

A small Python HTTP service (Flask or FastAPI), bound to `127.0.0.1` only. PHP calls it via cURL with a shared-secret header. Chosen by the user over a CLI/subprocess approach.

**Operational implication:** this requires the Python service (`backend/app.py`) to run continuously on the hosting environment — some process supervisor (systemd, supervisor, or a real WSGI server like gunicorn/waitress behind a reverse proxy). Unlike a subprocess-per-request model, this is a standing service to deploy and keep alive. Confirm the actual hosting supports this before deploying.

**Flow (as implemented):**
1. `frontend/public/index.php` renders the whole questionnaire in one page (grouped by chapter), generically from `schema.json` (via `FormRenderer.php`) — no field is hardcoded.
2. `frontend/public/assets/wizard.js` evaluates `depends_on` client-side (mirroring the same closed grammar) for live show/hide as the user answers, and on submit collects the current values into a plain JSON object, **omitting any key whose value is null** (important: an absent key means "not answered" to the Python validator; an explicit `null` is treated as a real — but invalid — answer and fails type validation).
3. `frontend/public/submit.php` does a fast, friendly first-pass check (required-field messages) via `ConditionEvaluator.php` + `SchemaLoader.php`, then forwards the **raw submitted answers object** (not a PHP-reconstructed version) to the Python service via `GeneratorClient.php` (cURL, shared-secret header) — Python re-validates independently and is the actual source of truth.
4. `backend/app.py`'s `/generate` endpoint re-validates via `validators.resolve_answers`, renders the docx via `generator.generate` (docxtpl), and returns it as the HTTP response body (in-memory `BytesIO`, no temp file).
5. `submit.php` streams the response body straight back to the browser as a download. **No temporary files are written on either side** — the whole round trip is in-memory, so there's nothing to clean up.

**Security notes:**
- Service listens on loopback only (`app.run(host="127.0.0.1", ...)`, hardcoded, not configurable via env var); never expose it on a public interface.
- Shared-secret header (`X-Bylaws-Secret`) compared with `hmac.compare_digest` (constant-time) between PHP and the service; unauthenticated requests get a 401 before any parsing happens.
- Every value in the incoming JSON is treated as untrusted regardless of source — `validators.resolve_answers` re-validates types/options/required-ness/`depends_on` from scratch against the compiled schema before anything reaches the Jinja render context (a data-integrity concern even without code-injection risk, since this is a legal document).
- `MAX_CONTENT_LENGTH` caps the request body size; a request timeout should be configured at the WSGI-server level in production (e.g. `gunicorn --timeout 30`), not in application code.
- No temp answer/output files exist to worry about leaking or cleaning up (see Flow above).

## 6. Repo layout (as built)

```
bylaws-generator/            (this repo: C:\workspace\bylaws)
├── docs/
│   ├── recon_report.md      # full ~116-point recon findings
│   ├── architecture.md      # this file
│   └── INTEGRATION.md       # deploying it, and embedding it in an existing site via iframe
├── requirements.txt          # Python runtime deps (see docs/INTEGRATION.md for the deployment story)
├── schema/
│   ├── source/*.yaml         # one file per chapter/group (39 files, 135 questions total)
│   ├── build_schema.py       # compiles YAML -> schema.json
│   └── schema.json           # generated; not hand-edited; consumed by both PHP and Python
├── template/
│   ├── build_template.py     # builds takanon_master.docx from the source docx, chapter by chapter
│   ├── edit_helpers.py        # run-splitting-safe tagging helpers + the document-wide bracket/blank sweep
│   ├── clause_numbers.py      # resolves Word list auto-numbering into literal, fixed clause numbers
│   ├── cross_references.py    # turns the ~34 internal "תקנה N" references into real Word hyperlinks
│   ├── comments_xml.py        # writes the lawyer-review comment bodies into the docx comments part
│   ├── front_matter.py        # cover page + footer (textbox content the other passes can't reach)
│   ├── polish.py              # final pass: page breaks, drafting-scaffold colours, font uniformity
│   └── takanon_master.docx   # generated docxtpl-tagged master template (all 44 chapters tagged)
├── backend/                  # Python — HTTP service
│   ├── app.py                 # Flask endpoint (/health, /generate): shared-secret auth, in-memory render+return
│   ├── generator.py            # validates answers against schema.json, renders via docxtpl
│   ├── schema_loader.py, conditions.py (shared depends_on grammar), validators.py
│   └── tests/
│       ├── fixtures/sample_answers_basic.json
│       ├── test_generate.py    # regression check: renders defaults + maximally-alternate answers, asserts
│       │                        # zero leftover "[...]" brackets or unrendered {{ }}/{% %} tags anywhere
│       └── random_run.py       # manual QA harness: random-but-explicit answer sets + a readable report
├── frontend/                  # PHP — generic wizard driven by schema.json
│   ├── config.example.php    # copy to config.php (gitignored): shared secret, service URL, frame ancestors
│   ├── embed-snippet.html    # copy-paste block for the host site (iframe + auto-resize listener)
│   ├── public/
│   │   ├── index.php          # renders the whole questionnaire in one page, grouped by chapter
│   │   │                       # (?embed=1 = iframe mode: no page title/background of its own)
│   │   ├── submit.php          # first-pass validation + forwards raw answers to GeneratorClient
│   │   └── assets/ (rtl.css, wizard.js -- client-side depends_on evaluation + repeater UI + submission
│   │                            + iframe height reporting to the host page)
│   └── lib/ (SchemaLoader.php, ConditionEvaluator.php, FormRenderer.php, GeneratorClient.php,
│             ChapterTitles.php, Stages.php, Embed.php -- frame-ancestors/X-Frame-Options policy)
└── README.md                  # setup, local dev; docs/INTEGRATION.md for deployment + embedding
```

Note: no `frontend/storage/` or temp-file handling exists -- the generated docx is streamed straight through in-memory on both the Python and PHP sides (see section 5's Flow), so there was nothing to add there.

## 7. Embedding in the existing site: iframe, not a port

The questionnaire has to appear inside an existing site that cannot run PHP. The wizard is therefore hosted on its own PHP+Python host and embedded with an `<iframe>`, rather than being rewritten as a static/JS front end talking to the Python service directly. Step-by-step instructions live in [INTEGRATION.md](INTEGRATION.md); the reasoning is here.

Why not port the front end to static JS and drop PHP:
- The PHP layer is where the shared secret lives. Without a server-side hop, the browser would have to authenticate to the generator itself, which means either exposing the generator publicly or shipping the secret to the client. The loopback-only design in section 5 is the thing worth keeping.
- `submit.php` re-validates in schema order before forwarding (section 5), and the PHP wizard renders the whole form from `schema.json` server-side. Both would have to be rebuilt, doubling the number of places a schema change has to land.

What embedding actually required:
- **Framing policy** (`frontend/lib/Embed.php`). Default is `frame-ancestors 'none'` -- integration is an explicit, configured act, not the default posture. The configured host origins widen it. It also calls `header_remove('X-Frame-Options')`, because a globally-added `X-Frame-Options` from a host panel or security plugin is the single most common cause of a silently blank embed and the site owner never sees the console error.
- **Height, in one direction only.** An iframe does not grow with its contents, so the wizard measures itself and posts its height to the host page (`wizard.js`), which resizes the frame. The measurement uses `document.body`'s box rather than `documentElement.scrollHeight`: scrollHeight is clamped to the frame's own viewport, so once the host grows the frame to fit the tallest stage, scrollHeight can never report anything smaller and the frame ratchets up permanently, leaving a large blank gap under short stages. `body.embedded` is `display: flow-root` so child margins cannot collapse out of that measurement.
- **Scrolling is the host's job.** With auto-height there is no scrollbar inside the frame, so `window.scrollTo` has nothing to move. Stage changes post a `scrollToTop` request instead, and the host snippet scrolls the frame into view. The initial `showStage(0)` deliberately suppresses it -- a host page must not jump to the wizard just because it finished loading. The known cost is that the sticky TOC sidebar no longer sticks, since sticky positioning needs a scrollport.
- **A manual download link.** Some site builders wrap third-party embeds in a sandboxed iframe; without `allow-downloads`, the programmatic `a.click()` is ignored with no detectable error. The fallback link is therefore shown on every successful generation rather than only on failure, since there is nothing to detect.

Messages are posted only to the origins in `BYLAWS_ALLOWED_FRAME_ANCESTORS` (never `'*'`), and the snippet filters on both `event.origin` and a `source: 'bylaws-wizard'` marker. Nothing but a height integer and a scroll request crosses the boundary -- answers never leave the frame.
