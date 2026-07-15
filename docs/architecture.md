# Architecture — Bylaws Questionnaire Generator

Confirmed decisions (see `C:\Users\mmba1\.claude\plans\see-the-word-word-memoized-pinwheel.md` for the full project plan). This doc is the working reference for implementation; read this instead of re-deriving architecture from scratch each session.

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

## 3. Legal references, warnings, and notes

`legal_ref` and `help_he` stay UI-only, as originally decided: metadata for the **questionnaire only** (help text / tooltips), never part of the docxtpl render context. The render context Python builds and passes to docxtpl still contains only actual clause text/values (booleans, selected wording variants, filled-in numbers/names) — no explanatory prose, no law citations. Category-(d) "cannot be changed" items with no matching schema question (`type: note`, `warning_only: true`, e.g. `special_company_notice`) are recorded in the schema purely so the questionnaire can display them as context; they never reach the generator either.

**`warning_he` is the one exception, revised from the original all-UI-only design:** the goal is to let the user answer the whole questionnaire in one pass without stopping at every legally-sensitive question, then hand the finished .docx to a lawyer with every flagged clause already marked for review — rather than interrupting the flow to say "ask a lawyer" in the UI only. So in addition to being shown in the questionnaire (`FormRenderer.php`), each `warning_he` question also gets a **real Word review comment** (the kind that shows up in Word's Review pane, using the same `warning_he` text as the comment body) attached directly to its clause in the generated docx — precisely when that clause's answer triggers the concern (e.g. free text was actually entered, or a risk-carrying option was chosen), never when the clause doesn't apply.

Mechanically, this is baked into `template/tikanon_master.docx` once, at template-authoring time, not at generation time:
- `template/comments_xml.py` adds a `word/comments.xml` part (with one fixed-text `<w:comment>` per flagged question, id/author/date baked in) plus its content-type override and document relationship, via a zip-level post-processing step after `document.save()` — python-docx has no native model for comments, so this manipulates the OOXML package directly rather than fighting its internals for an unsupported feature. This part survives docxtpl's later render+save cycle because python-docx generically preserves package parts/relationships it doesn't have a specific model for.
- `template/edit_helpers.py` (`append_comment_range_start` / `prepend_comment_range_end` / `wrap_inline_conditional_comment`) splices the matching `<w:commentRangeStart>` / `<w:commentRangeEnd>` + `<w:commentReference>` XML directly inside the *same* `{% if %}...{% endif %}` text span already gating that clause. docxtpl renders by flattening the whole `document.xml` into one string and running it through Jinja2 — Jinja has no notion of XML structure, it just keeps or drops everything textually between a `{% if %}` and its `{% endif %}` — so placing raw (non-Jinja) comment-range XML inside that span makes docxtpl include or omit the comment exactly when the surrounding clause itself is included or omitted. No runtime Python code decides this at generation time; `generator.py` is unchanged.
- `template/build_template.py`'s `LAWYER_REVIEW_QUESTIONS` list registers which questions get a comment and fixes each one's numeric id; `backend/tests/test_generate.py`'s `assert_lawyer_review_comments()` renders the defaults and maximally-alternate fixtures and asserts the exact set of comment ids present in each, so a future template edit that accidentally drops a comment (or gates it on the wrong condition) fails the regression check.
- Two schema questions with `warning_he` (`additional_share_class_rights`, `additional_annual_meeting_topics`) have no template anchor yet at all — their answers aren't rendered into the docx in any form yet, independent of this feature (see the "not-yet-tagged additional_share_class branch" note in `tag_chapter_4_capital_amount`) — so they can't get a comment until that gap is closed.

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
│   └── architecture.md      # this file
├── schema/
│   ├── source/*.yaml         # one file per chapter/group (39 files, 135 questions total)
│   ├── build_schema.py       # compiles YAML -> schema.json
│   └── schema.json           # generated; not hand-edited; consumed by both PHP and Python
├── template/
│   ├── build_template.py     # builds tikanon_master.docx from the source docx, chapter by chapter
│   ├── edit_helpers.py        # run-splitting-safe tagging helpers + the document-wide bracket/blank sweep
│   └── tikanon_master.docx   # generated docxtpl-tagged master template (all 44 chapters tagged)
├── backend/                  # Python — HTTP service
│   ├── app.py                 # Flask endpoint (/health, /generate): shared-secret auth, in-memory render+return
│   ├── generator.py            # validates answers against schema.json, renders via docxtpl
│   ├── schema_loader.py, conditions.py (shared depends_on grammar), validators.py
│   └── tests/
│       ├── fixtures/sample_answers_basic.json
│       └── test_generate.py    # regression check: renders defaults + maximally-alternate answers, asserts
│                                # zero leftover "[...]" brackets or unrendered {{ }}/{% %} tags anywhere
├── frontend/                  # PHP — generic wizard driven by schema.json
│   ├── config.example.php    # copy to config.php (gitignored) with the real shared secret + service URL
│   ├── public/
│   │   ├── index.php          # renders the whole questionnaire in one page, grouped by chapter
│   │   ├── submit.php          # first-pass validation + forwards raw answers to GeneratorClient
│   │   └── assets/ (rtl.css, wizard.js -- client-side depends_on evaluation + repeater UI + submission)
│   └── lib/ (SchemaLoader.php, ConditionEvaluator.php, FormRenderer.php, GeneratorClient.php, ChapterTitles.php)
└── README.md                  # setup, local dev, and deployment instructions
```

Note: no `frontend/storage/` or temp-file handling exists -- the generated docx is streamed straight through in-memory on both the Python and PHP sides (see section 5's Flow), so there was nothing to add there.
