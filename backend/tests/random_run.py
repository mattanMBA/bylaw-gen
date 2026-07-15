"""Manual QA harness: generate a RANDOM answer set, render the docx, and
write everything needed to review the result by hand.

Walks the schema in order (like validators.resolve_answers), evaluates
depends_on against the answers randomized so far, and gives every
applicable question an explicit random answer -- so the answers file is
exactly what generation used, with no hidden defaults to guess about.

Run from backend/:
    python tests/random_run.py               # fresh random seed each run
    python tests/random_run.py --seed 42     # reproducible run

Outputs (under tests/output/random_run_<seed>/):
    answers.json          -- the raw payload, as the wizard would submit it
    answers_readable.md   -- Hebrew labels + chosen values, grouped by
                             chapter, plus the list of questions that were
                             skipped as not-applicable -- use this to walk
                             through the docx and compare
    tikanon.docx          -- the generated document
"""
import argparse
import json
import os
import random
import sys

BACKEND_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, BACKEND_DIR)

from conditions import is_applicable
from generator import generate
from schema_loader import load_schema

OUTPUT_ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")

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


def write_readable(path, schema, answers, skipped, seed):
    lines = [
        "# תשובות אקראיות לבדיקה",
        "",
        f"- seed: `{seed}` (להרצה חוזרת: `python tests/random_run.py --seed {seed}`)",
        f"- נענו: {len(answers)} שאלות | דולגו (לא רלוונטיות): {len(skipped)}",
        "",
    ]
    current_chapter = None
    for question in schema:
        qid = question["id"]
        if qid not in answers:
            continue
        if question["chapter"] != current_chapter:
            current_chapter = question["chapter"]
            lines += [f"## פרק {current_chapter}", ""]
        ref = f" [{question['legal_ref']}]" if question.get("legal_ref") else ""
        lines.append(f"- **{question['label_he']}** (`{qid}`){ref}: {format_value(question, answers[qid])}")
    lines += ["", "## שאלות שדולגו (לא רלוונטיות לפי התשובות שהוגרלו)", ""]
    for qid in skipped:
        lines.append(f"- `{qid}`")
    lines.append("")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--seed", type=int, default=None, help="RNG seed for a reproducible run")
    parser.add_argument("--out", default=None, help="output directory (default: tests/output/random_run_<seed>)")
    args = parser.parse_args()

    seed = args.seed if args.seed is not None else random.SystemRandom().randint(1, 999999)
    rng = random.Random(seed)

    schema = load_schema()
    answers, skipped = randomize_answers(schema, rng)

    out_dir = args.out or os.path.join(OUTPUT_ROOT, f"random_run_{seed}")
    os.makedirs(out_dir, exist_ok=True)

    answers_path = os.path.join(out_dir, "answers.json")
    with open(answers_path, "w", encoding="utf-8") as f:
        json.dump(answers, f, ensure_ascii=False, indent=2)

    readable_path = os.path.join(out_dir, "answers_readable.md")
    write_readable(readable_path, schema, answers, skipped, seed)

    docx_path = os.path.join(out_dir, "tikanon.docx")
    generate(answers, output_path=docx_path)

    print(f"seed: {seed}")
    print(f"answered {len(answers)} questions, {len(skipped)} skipped as not-applicable")
    print(f"answers:  {answers_path}")
    print(f"readable: {readable_path}")
    print(f"docx:     {docx_path}")


if __name__ == "__main__":
    main()
