"""Manual QA harness: generate a RANDOM answer set, render the docx, and
write everything needed to review the result by hand.

Walks the schema in order (like validators.resolve_answers), evaluates
depends_on against the answers randomized so far, and gives every
applicable question an explicit random answer -- so the answers file is
exactly what generation used, with no hidden defaults to guess about.

Also reports which lawyer-review Word comments (see docs/architecture.md
section 3) each generated document ended up carrying, and cross-checks that
set against an independently-derived expectation -- so a run surfaces a
mis-gated comment, not just a mis-rendered clause.

Run from backend/:
    python tests/random_run.py               # fresh random seed each run
    python tests/random_run.py --seed 42     # reproducible run
    python tests/random_run.py --count 5     # 5 runs, seeds chosen so that
                                             # every flagged comment appears
                                             # in at least one of them

Outputs (under tests/output/random_run_<seed>/):
    answers.json          -- the raw payload, as the wizard would submit it
    answers_readable.md   -- Hebrew labels + chosen values, grouped by
                             chapter, the lawyer-review comments present in
                             the docx, plus the list of questions that were
                             skipped as not-applicable -- use this to walk
                             through the docx and compare
    takanon.docx          -- the generated document
"""
import argparse
import io
import json
import os
import random
import re
import sys
import zipfile

BACKEND_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REPO_ROOT = os.path.dirname(BACKEND_DIR)
sys.path.insert(0, BACKEND_DIR)
sys.path.insert(0, os.path.join(REPO_ROOT, "template"))

from build_template import COMMENT_ID
from conditions import is_applicable
from generator import generate
from schema_loader import load_schema

OUTPUT_ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")
ID_TO_QID = {v: k for k, v in COMMENT_ID.items()}

FOUNDER_NAMES = ["ישראל ישראלי", "ישראלה כהן", "יוסי לוי", "דנה מזרחי", "אבי פרץ", "רונית שפירא"]
FOUNDER_ADDRESSES = [
    "רחוב הרצל 10, תל אביב",
    "שדרות בן גוריון 5, חיפה",
    "רחוב יפו 23, ירושלים",
    "רחוב הנשיא 8, רחובות",
    "דרך העצמאות 14, באר שבע",
]


def random_text(rng, qid):
    """A short, unique, findable-in-the-docx text value. The (qid/NNN)
    marker lets you grep the rendered document back to the question."""
    return f"טקסט בדיקה אקראי ({qid}/{rng.randint(100, 999)})"


def random_number(rng, question):
    qid = question["id"]
    if "pct" in qid:
        return rng.randint(51, 95)
    default = question.get("default")
    if isinstance(default, (int, float)) and not isinstance(default, bool) and default > 0:
        low = max(1, int(default) // 2)
        high = max(low + 1, int(default) * 2)
        return rng.randint(low, high)
    return rng.randint(1, 60)


def random_repeater(rng, question):
    rows = []
    n_rows = rng.randint(max(1, question.get("min_items", 1)), 3)
    names = rng.sample(FOUNDER_NAMES, n_rows)
    for i in range(n_rows):
        row = {}
        for field in question["fields"]:
            fid = field["id"]
            if fid == "name":
                row[fid] = names[i]
            elif fid == "address":
                row[fid] = rng.choice(FOUNDER_ADDRESSES)
            elif fid == "id_number":
                row[fid] = str(rng.randint(100000000, 999999999))
            elif field["type"] == "number":
                row[fid] = rng.randint(1000, 100000)
            else:
                row[fid] = random_text(rng, f"{question['id']}.{fid}")
        rows.append(row)
    return rows


def random_value(rng, question):
    qtype = question["type"]
    if qtype == "boolean":
        return rng.choice([True, False])
    if qtype == "number":
        return random_number(rng, question)
    if qtype == "text":
        # An optional free-text question is often genuinely left blank by a
        # real user, and a blank answer is exactly what suppresses the clause
        # (and its lawyer-review comment) -- so exercise that branch too
        # rather than always filling every optional field.
        if not question.get("required") and rng.random() < 0.3:
            return ""
        return random_text(rng, question["id"])
    if qtype == "select":
        return rng.choice(question["options"])["value"]
    if qtype == "multiselect":
        options = [opt["value"] for opt in question["options"]]
        min_picks = 1 if question.get("required") else 0
        return rng.sample(options, rng.randint(min_picks, len(options)))
    if qtype == "repeater":
        return random_repeater(rng, question)
    raise ValueError(f"unhandled question type '{qtype}' for '{question['id']}'")


def randomize_answers(schema, rng):
    """Returns (answers, skipped): `answers` maps every applicable
    non-note question id to a random value; `skipped` lists question ids
    that came out not-applicable given the randomized answers so far."""
    resolved = {}  # includes None for skipped -- what is_applicable needs
    answers = {}
    skipped = []
    for question in schema:
        if question["type"] == "note":
            continue
        qid = question["id"]
        if not is_applicable(question, resolved):
            resolved[qid] = None
            skipped.append(qid)
            continue
        value = random_value(rng, question)
        resolved[qid] = value
        answers[qid] = value
    return answers, skipped


def comments_in_docx(doc):
    """The lawyer-review comment ids actually present in a rendered document,
    as (id, question_id) pairs. Asserts the three markers Word needs
    (commentRangeStart / commentRangeEnd / commentReference) agree, so a
    half-inserted range is a hard failure rather than a silent oddity.
    """
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    with zipfile.ZipFile(buf) as z:
        doc_xml = z.read("word/document.xml").decode("utf-8")
    starts = set(re.findall(r'commentRangeStart w:id="(\d+)"', doc_xml))
    ends = set(re.findall(r'commentRangeEnd w:id="(\d+)"', doc_xml))
    refs = set(re.findall(r'commentReference w:id="(\d+)"', doc_xml))
    assert starts == ends == refs, f"mismatched comment markers: start={starts} end={ends} ref={refs}"
    return [(int(i), ID_TO_QID[int(i)]) for i in sorted(starts, key=int)]


def link_integrity(doc):
    """(link_count, dangling) for the internal clause hyperlinks.

    A dangling link is one whose target bookmark isn't in this document --
    which happens if a link points into a clause that this answer set omitted.
    template/cross_references.py only links unconditional clauses precisely to
    keep this at zero, so any dangling link is a regression.
    """
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    with zipfile.ZipFile(buf) as z:
        doc_xml = z.read("word/document.xml").decode("utf-8")
    anchors = re.findall(r'<w:hyperlink[^>]*w:anchor="(clause_[^"]+)"', doc_xml)
    bookmarks = set(re.findall(r'<w:bookmarkStart[^>]*w:name="(clause_[^"]+)"', doc_xml))
    return len(anchors), sorted(set(a for a in anchors if a not in bookmarks))


def expected_comment_qids(answers):
    """Which lawyer-review comments SHOULD appear, derived from the answers
    alone. Deliberately written independently of template/build_template.py so
    that comparing the two is a real check rather than a tautology.

    Note this is not simply "the answer is non-empty": several comments sit
    inside an enclosing conditional as well (the two clawback comments are
    nested in authority_delegation_clause_included, the CEO-section ones in
    ceo_appointed, transfer_extra_mechanisms in the ROFR block), and two
    trigger on a choice being declined rather than filled in.
    """

    def filled(qid):
        value = answers.get(qid)
        if isinstance(value, str):
            return bool(value.strip())
        if isinstance(value, list):
            return bool(value)
        return bool(value)

    ceo = answers.get("ceo_appointed") is True
    delegation = answers.get("authority_delegation_clause_included") is True
    rofr = answers.get("transfer_restriction_included") is True

    triggers = {
        # Declined / risk-carrying choices -- trigger on the value itself.
        "transfer_restriction_included": answers.get("transfer_restriction_included") is False,
        "ceo_appointed": ceo,
        "exemption_from_liability_included": answers.get("exemption_from_liability_included") is True,
        # Nested inside an enclosing conditional as well as their own.
        "authority_clawback_included": delegation and answers.get("authority_clawback_included") is True,
        "board_ceo_clawback_included": delegation and answers.get("board_ceo_clawback_included") is True,
        "ceo_appointment_mechanism_details": ceo and filled("ceo_appointment_mechanism_details"),
        "transfer_extra_mechanisms": rofr and filled("transfer_extra_mechanisms"),
    }
    # Everything else: its own gate is already enforced by depends_on while
    # randomizing, so a filled value is the whole trigger.
    for qid in COMMENT_ID:
        triggers.setdefault(qid, filled(qid))
    return {qid for qid, on in triggers.items() if on}


def find_covering_seeds(schema, count, rng, attempts=4000):
    """Picks `count` seeds whose runs collectively trigger every flagged
    comment at least once, so a multi-run batch is actually useful for
    reviewing all of them. Falls back to plain random seeds if no covering
    combination turns up.
    """
    all_flagged = set(COMMENT_ID)
    pool = []
    for _ in range(attempts):
        seed = rng.randint(1, 999999)
        answers, _ = randomize_answers(schema, random.Random(seed))
        pool.append((seed, expected_comment_qids(answers)))

    # Greedy set cover, then top up to `count` with the most-productive seeds.
    chosen, covered = [], set()
    while len(chosen) < count:
        best = max(pool, key=lambda p: len(p[1] - covered), default=None)
        if best is None:
            break
        chosen.append(best[0])
        covered |= best[1]
        pool.remove(best)
        if covered == all_flagged and len(chosen) >= count:
            break
    while len(chosen) < count:
        chosen.append(rng.randint(1, 999999))
    return chosen, covered == all_flagged


def option_label(question, value):
    for opt in question.get("options", []):
        if opt["value"] == value:
            return opt["label_he"]
    return str(value)


def format_value(question, value):
    qtype = question["type"]
    if qtype == "boolean":
        return "כן" if value else "לא"
    if qtype == "select":
        return f"{option_label(question, value)} ({value})"
    if qtype == "multiselect":
        if not value:
            return "— (לא נבחר דבר)"
        return ", ".join(f"{option_label(question, v)} ({v})" for v in value)
    if qtype == "repeater":
        lines = []
        for i, row in enumerate(value, 1):
            parts = ", ".join(f"{f['label_he']}: {row[f['id']]}" for f in question["fields"])
            lines.append(f"    {i}. {parts}")
        return "\n" + "\n".join(lines)
    return str(value)


def write_readable(path, schema, answers, skipped, seed, comments, warning_texts):
    lines = [
        "# תשובות אקראיות לבדיקה",
        "",
        f"- seed: `{seed}` (להרצה חוזרת: `python tests/random_run.py --seed {seed}`)",
        f"- נענו: {len(answers)} שאלות | דולגו (לא רלוונטיות): {len(skipped)}",
        f"- הערות לבדיקת עורך דין במסמך: {len(comments)}",
        "",
        "## הערות לבדיקת עורך דין שמופיעות במסמך",
        "",
    ]
    if comments:
        for cid, qid in comments:
            lines.append(f"- **`{qid}`** (הערה {cid} ב-Word): {warning_texts.get(qid, '')}")
    else:
        lines.append("- (אין הערות במסמך זה)")
    lines.append("")

    current_chapter = None
    for question in schema:
        qid = question["id"]
        if qid not in answers:
            continue
        if question["chapter"] != current_chapter:
            current_chapter = question["chapter"]
            lines += [f"## פרק {current_chapter}", ""]
        ref = f" [{question['legal_ref']}]" if question.get("legal_ref") else ""
        flag = " 🖊️" if qid in COMMENT_ID else ""
        lines.append(
            f"- **{question['label_he']}** (`{qid}`){ref}{flag}: {format_value(question, answers[qid])}"
        )
    lines += ["", "## שאלות שדולגו (לא רלוונטיות לפי התשובות שהוגרלו)", ""]
    for qid in skipped:
        lines.append(f"- `{qid}`")
    lines.append("")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def load_warning_texts(schema):
    return {q["id"]: q.get("warning_he", "") for q in schema if q["id"] in COMMENT_ID}


def do_run(schema, seed, out_dir, warning_texts):
    answers, skipped = randomize_answers(schema, random.Random(seed))
    os.makedirs(out_dir, exist_ok=True)

    answers_path = os.path.join(out_dir, "answers.json")
    with open(answers_path, "w", encoding="utf-8") as f:
        json.dump(answers, f, ensure_ascii=False, indent=2)

    docx_path = os.path.join(out_dir, "takanon.docx")
    doc = generate(answers, output_path=docx_path)
    comments = comments_in_docx(doc)
    links, dangling = link_integrity(doc)

    readable_path = os.path.join(out_dir, "answers_readable.md")
    write_readable(readable_path, schema, answers, skipped, seed, comments, warning_texts)

    actual = {qid for _, qid in comments}
    expected = expected_comment_qids(answers)
    return {
        "seed": seed,
        "answers": len(answers),
        "skipped": len(skipped),
        "comments": comments,
        "links": links,
        "dangling": dangling,
        "missing": sorted(expected - actual),
        "unexpected": sorted(actual - expected),
        "out_dir": out_dir,
        "docx": docx_path,
        "readable": readable_path,
        "answers_json": answers_path,
    }


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--seed", type=int, default=None, help="RNG seed for a reproducible run")
    parser.add_argument("--count", type=int, default=1, help="number of documents to generate")
    parser.add_argument("--out", default=None, help="output directory (default: tests/output/random_run_<seed>)")
    args = parser.parse_args()

    schema = load_schema()
    warning_texts = load_warning_texts(schema)

    if args.count == 1:
        seeds = [args.seed if args.seed is not None else random.SystemRandom().randint(1, 999999)]
        full_coverage = None
    else:
        picker = random.Random(args.seed) if args.seed is not None else random.SystemRandom()
        seeds, full_coverage = find_covering_seeds(schema, args.count, picker)

    results = []
    for i, seed in enumerate(seeds, 1):
        if args.out and args.count == 1:
            out_dir = args.out
        elif args.out:
            out_dir = os.path.join(args.out, f"random_run_{seed}")
        else:
            out_dir = os.path.join(OUTPUT_ROOT, f"random_run_{seed}")
        result = do_run(schema, seed, out_dir, warning_texts)
        results.append(result)
        print(
            f"[{i}/{len(seeds)}] seed={seed}  answered={result['answers']}  "
            f"skipped={result['skipped']}  comments={len(result['comments'])}  "
            f"links={result['links']}  -> {out_dir}"
        )

    if len(results) == 1:
        r = results[0]
        print(f"answers:  {r['answers_json']}")
        print(f"readable: {r['readable']}")
        print(f"docx:     {r['docx']}")

    print()
    print(f"Lawyer-review comment coverage across {len(results)} run(s):")
    seen = {}
    for r in results:
        for _, qid in r["comments"]:
            seen.setdefault(qid, []).append(r["seed"])
    for qid in COMMENT_ID:
        hits = seen.get(qid, [])
        print(f"  {'OK ' if hits else '-- '}{qid}: {hits if hits else 'not triggered'}")
    if full_coverage is False:
        print("  (note: no seed combination found that covers every comment -- try a larger --count)")

    broken = [r for r in results if r["dangling"]]
    if broken:
        print()
        print("DANGLING clause links (target clause omitted from that document):")
        for r in broken:
            print(f"  seed {r['seed']}: {r['dangling']}")

    problems = [r for r in results if r["missing"] or r["unexpected"]]
    print()
    if problems:
        print("MISMATCH between expected and rendered comments:")
        for r in problems:
            if r["missing"]:
                print(f"  seed {r['seed']}: expected but absent: {r['missing']}")
            if r["unexpected"]:
                print(f"  seed {r['seed']}: present but unexpected: {r['unexpected']}")
        return 1

    if broken:
        return 1
    print(f"Comment gating matches expectations in all {len(results)} run(s).")
    print(f"Clause links resolve in all {len(results)} run(s) "
          f"({sum(r['links'] for r in results)} link(s) checked).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
