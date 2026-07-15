"""Regression test: render the full document under both an all-defaults
answer set and a maximally-alternate answer set (every branch/option
flipped from its default), and assert neither leaves behind a stray
"[...]" bracket note or an unrendered {{ }}/{% %} tag anywhere in the
document. This is the same check used manually during development of
template/build_template.py -- run this after any future template or schema
change to catch a missed gate or a broken tag quickly.

Also checks the lawyer-review Word comments (see docs/architecture.md
section 3 and template/edit_helpers.py): each schema `warning_he` question
should produce a real commentRangeStart/commentRangeEnd/commentReference
triple in the rendered docx exactly when its answer triggers it, and not
otherwise.

Run from backend/:  python tests/test_generate.py
"""
import json
import os
import re
import sys
import zipfile

BACKEND_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REPO_ROOT = os.path.dirname(BACKEND_DIR)
sys.path.insert(0, BACKEND_DIR)
sys.path.insert(0, os.path.join(REPO_ROOT, "template"))

import docx

from build_template import COMMENT_ID
from generator import generate

FIXTURES_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fixtures")

# Questions whose warning_he trigger is NOT satisfied by maximally_alternate_answers()
# (either because that fixture explicitly sets the opposite value, or because
# ceo_appointed=False there makes the whole CEO section render as "not
# applicable" regardless of ceo_appointment_mechanism_details' own value).
NOT_TRIGGERED_IN_MAXIMALLY_ALTERNATE = {
    "ceo_appointment_mechanism_details",
    "transfer_restriction_included",
    "board_ceo_clawback_included",
    "ceo_appointed",
}


def load_basic_answers():
    with open(os.path.join(FIXTURES_DIR, "sample_answers_basic.json"), encoding="utf-8") as f:
        return json.load(f)


def maximally_alternate_answers():
    answers = load_basic_answers()
    answers.update(
        {
            "company_name_secondary": "Example Tech",
            "share_capital_par_value": "no_par",
            "additional_share_class": True,
            "additional_share_class_name": "בכורה",
            "additional_share_class_rights": "עדיפות בדיבידנד.",
            "company_purpose_type": "excluding",
            "company_purpose_excluded": "ייצור נשק.",
            "veto_rights_exist": True,
            "veto_rights_reference": "הסכם בעלי מניות",
            "capital_change_majority_type": "custom",
            "capital_change_majority_custom_pct": 60,
            "class_meeting_majority_type": "custom",
            "class_meeting_majority_custom_pct": 70,
            "preemption_right_on_issuance": "waived_unless_majority",
            "preemption_override_majority_type": "custom",
            "preemption_override_majority_custom_pct": 55,
            "forfeiture_mechanism_included": False,
            "transfer_restriction_included": True,
            "rofr_offer_response_days": 10,
            "rofr_exercise_days": 10,
            "rofr_closing_days": 10,
            "transfer_extra_mechanisms": ["rofo", "bring_along", "tag_along"],
            "lock_up_period_included": True,
            "lock_up_period_months": 6,
            "restate_transfer_conditions_in_deed": True,
            "additional_shareholder_rights": "זכות מידע מורחבת.",
            "additional_shareholder_obligations": "איסור גילוי מידע.",
            "ceo_appointed": False,
            "board_granted_ceo_powers": True,
            "additional_organs_defined": True,
            "additional_organs_list": "יועץ משפטי.",
            "residual_authority_organ": "ceo",
            "authority_delegation_clause_included": True,
            "authority_clawback_included": True,
            "authority_clawback_organ": 'המנכ"ל',
            "authority_clawback_matter": "ניהול כספים",
            "authority_clawback_duration": "שנה",
            "board_ceo_clawback_included": False,
            "additional_general_meeting_topics": "אישור תקציב שנתי.",
            "annual_meeting_waived": True,
            "auditor_multi_year_appointment_allowed": True,
            "additional_annual_meeting_topics": "סקירת אסטרטגיה.",
            "custom_meeting_notice_rules": True,
            "custom_meeting_notice_rules_text": "הודעה תימסר בווטסאפ.",
            "single_shareholder_company": False,
            "general_meeting_chairperson_mode": "none_required",
            "prohibit_proxy_voting": False,
            "proxy_deposit_hours": 96,
            "exclude_remote_meetings": True,
            "written_voting_mechanism_adopted": "full",
            "general_meeting_voting_method": "other",
            "general_meeting_voting_method_other_text": "הצבעה משוקללת.",
            "default_majority_type": "custom",
            "default_majority_custom_pct": 67,
            "director_count_setter": "board",
            "max_director_count": 5,
            "director_appointment_mechanism": "combined",
            "director_appointment_mechanism_details": "שילוב מינוי דירקטוריון ואסיפה.",
            "deferred_director_appointment_clause_included": True,
            "corporate_entity_as_director_allowed": False,
            "director_dismissal_mechanism": "board_can_dismiss_any",
            "absence_termination_included": True,
            "absence_consecutive_meetings": 2,
            "absence_meetings_per_year": 3,
            "board_may_convene_meeting_to_fill_vacancies": True,
            "alternate_directors_allowed": True,
            "board_powers_clause_style": "generic",
            "additional_board_topics": "פיקוח על סיכונים.",
            "dividend_approval_mechanism": "other",
            "board_chair_included": True,
            "board_chair_selector": "general_meeting",
            "board_chair_term_limit_years": 3,
            "convene_meeting_min_directors": 3,
            "no_meeting_convened_deadline_days": 10,
            "board_meeting_advance_notice_hours": 12,
            "custom_board_notice_detail_rules": True,
            "custom_board_notice_detail_rules_text": "יש לצרף תקציר דוח כספי.",
            "board_meeting_no_notice_if_unanimous_consent_allowed": False,
            "remote_board_meetings_excluded": True,
            "written_board_resolutions_excluded": True,
            "board_minutes_custom_rules": True,
            "board_minutes_custom_rules_text": "הקלטה חובה.",
            "board_quorum_mode": "specific_directors_required",
            "board_quorum_specific_directors_text": "שני דירקטורים לפחות",
            "board_voting_method": "weighted_by_appointer",
            "board_chair_casting_vote_excluded": True,
            "non_board_committee_members_prohibited": True,
            "committee_decisions_advisory_only": True,
            "additional_non_delegable_topics": "עסקאות בעלי עניין.",
            "ceo_appointment_mechanism": "other_mechanism",
            "ceo_appointment_mechanism_details": "מינוי בידי האסיפה הכללית.",
            "exemption_from_liability_included": True,
            "indemnification_mechanism": ["advance", "retroactive"],
            "auditor_fee_setter": "general_meeting",
            "dividend_forfeiture_years": 4,
            "dividend_further_restrictions": "הגבלה נוספת.",
            "merger_restriction_included": True,
            "merger_restriction_text": "תנאי מיזוג מיוחדים.",
            "squeeze_out_threshold_pct": 85,
            "donation_cap_type": "fixed_amount",
            "donation_cap_amount": 20000,
            "donation_approval_organ": "general_meeting",
            "minutes_mechanism_custom": True,
            "minutes_mechanism_custom_text": "הקלטת וידאו של כל הישיבות.",
            "additional_registry_fields": "מספר טלפון.",
            "notice_channels": ["mail", "newspaper", "fax", "email"],
            "notice_domestic_hours": 48,
            "notice_foreign_days": 14,
            "amendment_majority_type": "custom",
            "amendment_majority_custom_pct": 80,
            "amendment_subject_to_external_agreement": True,
            "amendment_external_agreement_reference": "הסכם משקיעים",
        }
    )
    return answers


def assert_no_leftover_tags(answers, label):
    doc = generate(answers)
    issues = []
    for i, p in enumerate(doc.docx.paragraphs):
        t = p.text
        if "[" in t or "]" in t:
            issues.append((i, "bracket", t[:150]))
        if "{{" in t or "{%" in t:
            issues.append((i, "unrendered_jinja", t[:150]))
    if issues:
        details = "\n".join(f"  para {i} [{kind}]: {t}" for i, kind, t in issues)
        raise AssertionError(f"{label}: {len(issues)} leftover tag(s) found:\n{details}")
    print(f"{label}: OK ({len(doc.docx.paragraphs)} paragraphs, 0 leftover tags)")


def present_comment_ids(answers):
    """Renders `answers` and returns the set of comment ids that have a
    complete, well-formed commentRangeStart/commentRangeEnd/commentReference
    triple in the resulting document.xml.
    """
    doc = generate(answers)
    buf = __import__("io").BytesIO()
    doc.save(buf)
    buf.seek(0)
    with zipfile.ZipFile(buf) as z:
        doc_xml = z.read("word/document.xml").decode("utf-8")
    start_ids = set(int(m) for m in re.findall(r'commentRangeStart w:id="(\d+)"', doc_xml))
    end_ids = set(int(m) for m in re.findall(r'commentRangeEnd w:id="(\d+)"', doc_xml))
    ref_ids = set(int(m) for m in re.findall(r'commentReference w:id="(\d+)"', doc_xml))
    assert start_ids == end_ids == ref_ids, (
        f"mismatched comment markers -- start:{start_ids} end:{end_ids} ref:{ref_ids}"
    )
    return start_ids


def assert_lawyer_review_comments():
    all_ids = set(COMMENT_ID.values())

    defaults_ids = present_comment_ids(load_basic_answers())
    # Only ceo_appointed (default: true) should be flagged with all other
    # answers left at their schema defaults/blank.
    expected_defaults = {COMMENT_ID["ceo_appointed"]}
    assert defaults_ids == expected_defaults, f"defaults: expected {expected_defaults}, got {defaults_ids}"

    alt_ids = present_comment_ids(maximally_alternate_answers())
    expected_alt = all_ids - {COMMENT_ID[qid] for qid in NOT_TRIGGERED_IN_MAXIMALLY_ALTERNATE}
    assert alt_ids == expected_alt, f"maximally-alternate: expected {expected_alt}, got {alt_ids}"

    print(f"lawyer-review comments: OK ({len(all_ids)} registered, {len(expected_alt)} triggered by the alt fixture)")


def main():
    assert_no_leftover_tags(load_basic_answers(), "defaults")
    assert_no_leftover_tags(maximally_alternate_answers(), "maximally-alternate")
    assert_lawyer_review_comments()
    print("All checks passed.")


if __name__ == "__main__":
    main()
