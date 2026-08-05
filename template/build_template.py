"""Builds template/takanon_master.docx (the docxtpl-tagged template) from
the original source document, by applying targeted edits chapter by chapter.

STATUS: all 44 chapters covered. Every chapter with schema questions
(see docs/recon_report.md for the full inventory) has its {{ }}/{% %} tags
wired up chapter-by-chapter below; chapters with no customization points
(1, 10, 17, 25, 27, 37) are left untouched aside from the global bracket/
blank safety-net sweep. Verified end-to-end with both an all-defaults answer
set and a maximally-alternate answer set (every branch/option flipped from
its default) -- both render with zero leftover "[...]" bracket notes and
zero unrendered {{ }}/{% %} tags (see the QA scan approach used during
development: render, then grep every paragraph for stray brackets or tags).

Known simplifications/limitations, documented inline at each site:
- A handful of clauses (ch.9 lock-up, ch.11/33 "add conditions" notes,
  ch.34 exemption clause, ch.33.8 officer appointment mechanism) had no
  ready-made source wording for their alternate branch, so minimal original
  boilerplate was authored instead of translating existing legal text.
- ch.34's indemnification section (34.3) is gated as one bundle rather than
  finely split between "advance" and "retroactive" mechanisms, since the
  source text cross-references them in a complex way that risked a mis-split
  under time pressure.
- Hebrew grammatical gender agreement can be slightly off in a few spots
  where an organ-name variable is substituted into prose written for a
  specific (grammatically gendered) organ -- cosmetic, not a content error.
- A few "bare numbered clause" artifacts appear when a clause's operative
  text is entirely conditional and the condition is false (e.g. "(ד)" with
  nothing after it) -- cosmetic, not a content or numbering error, since our
  fixed-numbering strategy means clause numbers never renumber around this.

Run from the repo root:  python template/build_template.py
"""
import json
import os
import sys

import docx

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from comments_xml import write_comments_part
from cross_references import apply as apply_cross_references, build_clause_index
from front_matter import tag_cover_and_notes, tag_footers
from polish import (
    configure_toc_field,
    enable_field_update_on_open,
    layout_chapters,
    mark_chapter_outline_levels,
    remove_page_breaks,
    page_break_before_body,
    remove_punctuation_only_paragraphs,
    unify_text_formatting,
)
from edit_helpers import (
    append_comment_range_start,
    insert_paragraph_before,
    prepend_comment_range_end,
    remove_paragraph,
    replace_all_in_paragraph,
    replace_in_paragraph,
    replace_regex_in_paragraph,
    normalize_tag_runs,
    strip_brackets_and_blanks_everywhere,
    wrap_inline_conditional_comment,
)

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SOURCE_DOCX = os.path.join(REPO_ROOT, "מישל אוחיון - התקנון המודולרי - יוני 2026.docx")
OUTPUT_DOCX = os.path.join(REPO_ROOT, "template", "takanon_master.docx")
SCHEMA_JSON = os.path.join(REPO_ROOT, "schema", "schema.json")

BLANK_RUN = r"_{3,}"

# Lawyer-review comment ranges (see docs/architecture.md section 3): each
# schema question with a `warning_he` gets a real Word comment baked into
# the master template, gated on the SAME Jinja condition already used for
# its clause -- see template/edit_helpers.py's module docstring on how that
# works with a single docxtpl render pass. Registration order fixes each
# question's numeric comment id (Word doesn't care about the order, but a
# stable id keeps re-runs of this script deterministic).
LAWYER_REVIEW_QUESTIONS = [
    "additional_shareholder_rights",
    "additional_shareholder_obligations",
    "veto_rights_reference",
    "additional_organs_list",
    "additional_general_meeting_topics",
    "custom_meeting_notice_rules_text",
    "general_meeting_voting_method_other_text",
    "additional_board_topics",
    "custom_board_notice_detail_rules_text",
    "board_minutes_custom_rules_text",
    "additional_non_delegable_topics",
    "ceo_appointment_mechanism_details",
    "dividend_further_restrictions",
    "merger_restriction_text",
    "minutes_mechanism_custom_text",
    "amendment_external_agreement_reference",
    "director_appointment_mechanism_details",
    "transfer_restriction_included",
    "transfer_extra_mechanisms",
    "authority_clawback_included",
    "board_ceo_clawback_included",
    "exemption_from_liability_included",
    "ceo_appointed",
    "additional_share_class_rights",
    "additional_annual_meeting_topics",
]
COMMENT_ID = {qid: i + 1 for i, qid in enumerate(LAWYER_REVIEW_QUESTIONS)}


def _load_warning_texts():
    with open(SCHEMA_JSON, encoding="utf-8") as f:
        schema = json.load(f)["questions"]
    by_id = {q["id"]: q for q in schema}
    return {qid: by_id[qid]["warning_he"] for qid in LAWYER_REVIEW_QUESTIONS}


def tag_chapter_2(paras):
    # p75: heading "שם החברה [סעיף 18 לחוק]" -> strip the law-reference
    # bracket (legal refs are UI-only, per project rule).
    replace_in_paragraph(paras[75], " [סעיף 18 לחוק]", "")

    # p76: "...בעברית: ____________________________ בע״מ" -> company name tag.
    replace_regex_in_paragraph(paras[76], BLANK_RUN, "{{ company_name }}")

    # p77: "[ניתן לציין שם בשפה רשמית נוספת...]" is a pure drafting note with
    # no operative text of its own -- replace it with the actual optional
    # clause, gated on company_name_secondary being non-empty.
    replace_in_paragraph(
        paras[77],
        "[ניתן לציין שם בשפה רשמית נוספת: קרי, אנגלית או ערבית]",
        '{% if company_name_secondary %}לחברה שם רשמי נוסף: {{ company_name_secondary }}.{% endif %}',
    )


def tag_chapter_3_purpose(paras):
    # p79 heading: bracket ref auto-stripped by the global sweep, no manual edit needed.
    # p80: "[החברה תציין בתקנונה את מטרותיה על-פי אחת החלופות הבאות:] " -- pure
    # instruction, no operative text -- the global sweep will empty and
    # remove it entirely, no manual edit needed.

    # p81 (3.1, "unrestricted" alternative) stays as-is; wrapped in the if-branch.
    # p82 (3.2, "excluding" alternative): strip the bracket instruction that's
    # appended after the operative sentence, leaving just the operative text.
    replace_in_paragraph(
        paras[82],
        ": [במקרה של בחירה בחלופה זו, יש לפרט את סוגי העיסוקים האסורים – ולמחוק את סעיף 3.1] ",
        ": ",
    )
    # p83-85 are 3 empty numbered placeholders ("1)", "2)", "3)") meant for
    # the drafter to list excluded business types by hand -- our schema
    # collects this as one free-text field instead, so put the tag in the
    # first placeholder and drop the other two.
    paras[83].runs[-1].text += " {{ company_purpose_excluded }}"
    remove_paragraph(paras[84])
    remove_paragraph(paras[85])

    # p86 (3.3, "specific" alternative) stays as-is.
    # p87: "[במקרה של בחירה בחלופה זו, יש לפרט את סוגי העיסוקים בהם תעסוק
    # החברה]" -- pure instruction, auto-removed by the global sweep.
    # p88-90: same pattern as p83-85, for the specific-business-type list.
    paras[88].runs[-1].text += " {{ company_purpose_specific }}"
    remove_paragraph(paras[89])
    remove_paragraph(paras[90])

    # Structural branching: wrap the three alternatives in if/elif/elif/endif.
    # Anchors (paras[81], paras[82], paras[86], paras[91]) are captured
    # references to specific paragraph elements and stay valid regardless of
    # the removals above.
    insert_paragraph_before(paras[81], "{% if company_purpose_type == 'unrestricted' %}", style="Normal")
    insert_paragraph_before(paras[82], "{% elif company_purpose_type == 'excluding' %}", style="Normal")
    insert_paragraph_before(paras[86], "{% elif company_purpose_type == 'specific' %}", style="Normal")
    insert_paragraph_before(paras[91], "{% endif %}", style="Normal")


def tag_chapter_4_capital_amount(paras):
    # p91: heading "4.\tהון המניות הרשום של החברה [סעיפים 33,18 ו-34 לחוק]"
    replace_in_paragraph(paras[91], " [סעיפים 33,18 ו-34 לחוק]", "")

    # p92: "...הון המניות הרשום של החברה הוא ______ [להשלים כמות בספרות]
    # ___________________ [להשלים כמות במילים] ש"ח ערך נקוב מחולק ל-_________
    # [להשלים כמות בספרות] _______________________ [להשלים כמות במילים] מניות
    # רגילות בנות ____ [להשלים ערך נקוב למניה] ש"ח ערך נקוב כל אחת..."
    #
    # The source offers a digits AND a words blank for each of the first two
    # values; our schema only collects one numeric answer per value (no
    # Hebrew number-to-words conversion in scope), so each literal
    # replacement below covers a whole "digits-blank [note] words-blank
    # [note]" cluster at once, collapsing it to a single tag. Exact strings
    # taken from a run-level dump of the source paragraph.
    p = paras[92]
    replace_in_paragraph(
        p,
        " ______ [להשלים כמות בספרות]  ___________________ [להשלים כמות במילים]",
        " {{ share_capital_amount }}",
    )
    replace_in_paragraph(
        p,
        "_________ [להשלים כמות בספרות] _______________________ [להשלים כמות במילים]",
        "{{ share_count }}",
    )
    replace_in_paragraph(
        p,
        "____ [להשלים ערך נקוב למניה]",
        "{{ share_par_value_amount }}",
    )
    # Remaining "ול-______ [...] ______ [...]" tail on both p92/93 (par
    # branch) and p96 (no-par branch) is the additional-share-class capital
    # carve-out (additional_share_class/_name/_rights, schema/source/
    # 04_share_capital.yaml) -- gated on additional_share_class, with the
    # class's own name substituted in place of its two bracketed mentions.
    # The numeric blanks for the additional class's own share count/par
    # value have no corresponding schema question (out of scope, same as
    # the par-value amount blanks elsewhere), so they're left for the
    # global bracket/blank sweep to strip, same as everywhere else.
    replace_in_paragraph(
        paras[92],
        "(להלן: ״המניות הרגילות״), ול- ______ [להשלים כמות בספרות] ________________ [להשלים כמות במילים]",
        "(להלן: ״המניות הרגילות״){% if additional_share_class %}, ול- ______ [להשלים כמות בספרות] ________________ [להשלים כמות במילים]",
    )
    replace_in_paragraph(
        paras[93],
        "מניות _____ [להשלים סוג מניות נוסף אם וככל שקיים בחברה] בנות",
        "מניות {{ additional_share_class_name }} בנות",
    )
    replace_in_paragraph(
        paras[93],
        'ה__________").',
        'ה{{ additional_share_class_name }}").{% endif %}',
    )

    # The no-par branch's own share-count blanks were never tagged, so the
    # global sweep stripped them and the clause rendered with the number
    # missing entirely ("הון המניות של החברה מורכב מ- מניות ללא ערך נקוב").
    # Same digits-blank + words-blank collapse as the par branch above.
    replace_in_paragraph(
        paras[96],
        "מ- ___________ [להשלים כמות בספרות] [להשלים כמות במילים] _________________ מניות ללא ערך נקוב",
        "מ-{{ share_count }} מניות ללא ערך נקוב",
    )
    replace_in_paragraph(
        paras[96],
        "(להלן : ״המניות הרגילות״) ול- _________ [להשלים כמות בספרות] ______________ [להשלים כמות במילים] מניות [להשלים סוג מניות נוסף אם וככל שקיים בחברה] (להלן: ״המניות ה__________״).",
        "(להלן : ״המניות הרגילות״){% if additional_share_class %} ול- _________ [להשלים כמות בספרות] ______________ [להשלים כמות במילים] מניות {{ additional_share_class_name }} (להלן: ״המניות ה{{ additional_share_class_name }}״){% endif %}.",
    )

    # p92-93 = the par-value wording; p96 = the no-par-value wording (a
    # structural alternative, our #1 highest-impact global setting). p94/97
    # are pure drafting instructions introducing/explaining the choice --
    # auto-removed by the global sweep. p98 ("כל המניות הרגילות הינן שוות
    # זכויות...") is shared by both branches, so it anchors the {% endif %}.
    insert_paragraph_before(paras[92], "{% if share_capital_par_value == 'par' %}", style="Normal")
    insert_paragraph_before(paras[96], "{% else %}", style="Normal")
    insert_paragraph_before(paras[98], "{% endif %}", style="Normal")

    # additional_share_class_rights has no ready-made source wording (same
    # "no ready-made source wording" pattern as ch.9's lock-up clause and
    # ch.33.8's officer-appointment mechanism) -- authored as a fresh
    # sentence just after the par/no-par branch closes, so it applies
    # regardless of which capital-structure branch was chosen.
    p_rights = insert_paragraph_before(
        paras[98],
        "{% if additional_share_class %}לבעלי המניות ה{{ additional_share_class_name }} יהיו הזכויות הבאות: {{ additional_share_class_rights }}{% endif %}",
        style="Normal",
    )
    wrap_inline_conditional_comment(p_rights, COMMENT_ID["additional_share_class_rights"], "{% if additional_share_class %}")


def tag_chapter_5_liability(paras):
    # p108 heading, p109 intro (bracket auto-stripped, its remaining text
    # "אחריות של בעלי המניות מוגבלת כמפורט להלן:" applies to both branches,
    # no gating needed). p110 (5.1) is common to both branches EXCEPT the
    # "not less than par value" qualifier, which only makes sense for
    # par-value shares. p111 (5.2, reduced-consideration liability) is
    # entirely par-value-specific -- the source only marks where a no-par
    # alternative would go (a trailing bracket note) without supplying
    # actual alternative wording, so rather than inventing legal text we
    # don't have, this clause is simply omitted for a no-par-value company
    # (dropping an inapplicable clause is safer than fabricating one).
    replace_in_paragraph(
        paras[110],
        ", ולא פחות מהערך הנקוב של מניותיו.",
        "{% if share_capital_par_value == 'par' %}, ולא פחות מהערך הנקוב של מניותיו{% endif %}.",
    )
    insert_paragraph_before(paras[111], "{% if share_capital_par_value == 'par' %}", style="Normal")
    insert_paragraph_before(paras[112], "{% endif %}", style="Normal")


def tag_chapter_6_capital_changes(paras):
    # p115: "...ברוב של\t% [...]" -- the capital-changes majority (global
    # setting, ordinary vs. custom %, from 00_global.yaml).
    replace_in_paragraph(
        paras[115],
        "\t%",
        # No leading tab: this paragraph defines an underscore-leader tab stop
        # at 1952 twips, so keeping the source's tab made the filled-in value
        # render after a long underscore line ("ברוב של ______יותר מ-50%") --
        # the leader was the fill-in blank, and there's nothing to fill any
        # more once the majority is substituted.
        " {% if capital_change_majority_type == 'ordinary' %}יותר מ-50{% else %}{{ capital_change_majority_custom_pct }}{% endif %}%",
    )

    # p119: "...[ובכלל זה זכויות וטו הקבועות ב____]..." -- veto rights,
    # optional, gated on veto_rights_exist. Trailing drafting note on the
    # same paragraph is auto-stripped by the global sweep.
    replace_in_paragraph(
        paras[119],
        " [ובכלל זה זכויות וטו הקבועות ב____]",
        "{% if veto_rights_exist %} (ובכלל זה זכויות וטו הקבועות ב-{{ veto_rights_reference }}){% endif %}",
    )
    wrap_inline_conditional_comment(paras[119], COMMENT_ID["veto_rights_reference"], "{% if veto_rights_exist %}")

    # p124: "...או בהחלטה ברוב [יש לקבוע רוב להחלטה...] שתתקבל..." -- the
    # class-meeting majority (global setting, from 00_global.yaml).
    replace_in_paragraph(
        paras[124],
        " [יש לקבוע רוב להחלטה, כאמור – רוב רגיל או כל רוב אחר עליו תחליט החברה]",
        " {% if class_meeting_majority_type == 'ordinary' %}רגיל{% else %}של {{ class_meeting_majority_custom_pct }}%{% endif %}",
    )

    # p138/p142/p143 = the three pre-emption-right-on-issuance alternatives
    # (granted / waived / waived-unless-majority). p139-141 are pure
    # drafting notes between them -- p141 in particular ends in a bare ":"
    # after its bracket is removed, so it's explicitly deleted rather than
    # left to the generic sweep.
    replace_in_paragraph(paras[142], " או –", "")
    replace_in_paragraph(
        paras[143],
        "רגיל [או ברוב אחר שיוחלט עליו לעניו זה]",
        "{% if preemption_override_majority_type == 'ordinary' %}רגיל{% else %}של {{ preemption_override_majority_custom_pct }}%{% endif %}",
    )
    remove_paragraph(paras[139])
    remove_paragraph(paras[140])
    remove_paragraph(paras[141])

    insert_paragraph_before(paras[138], "{% if preemption_right_on_issuance == 'granted' %}", style="Normal")
    insert_paragraph_before(paras[142], "{% elif preemption_right_on_issuance == 'waived' %}", style="Normal")
    insert_paragraph_before(paras[143], "{% else %}", style="Normal")
    insert_paragraph_before(paras[144], "{% endif %}", style="Normal")


def tag_chapter_9_transfer_restriction(paras):
    # Chapter 9 heading (170) covers TWO concepts: the ROFR/transfer
    # restriction (9.1-9.3, paragraphs 175-186 -- genuinely optional per the
    # source's own note that omitting it triggers the balance-sheet
    # requirement) AND the public-offering ban + 50-shareholder cap
    # (paragraphs 187-188) which are NOT optional at all -- they're
    # mandatory statutory consequences of being a private company under
    # Israeli law, regardless of the ROFR choice. So only 175-186 are gated;
    # 187-188 always render. p171-173 are pure drafting/legal-background
    # notes, auto-removed by the global sweep.
    replace_in_paragraph(
        paras[177],
        "תוך ___ יום מעת קבלת ההודעה",
        "תוך {{ rofr_offer_response_days }} ימים מעת קבלת ההודעה",
    )
    replace_in_paragraph(
        paras[180],
        "תוך ___ ימי עסקים ממועד הודעתו",
        "תוך {{ rofr_exercise_days }} ימי עסקים ממועד הודעתו",
    )
    replace_in_paragraph(
        paras[183],
        "תוך __ ימים מתום הזמן המפורט",
        "תוך {{ rofr_closing_days }} ימים מתום הזמן המפורט",
    )
    # p186's bracket note only suggests *considering* a lock-up clause -- no
    # ready-made wording exists in the source (like ch.34's exemption
    # clause), so this is original boilerplate we're authoring, not a
    # translation of existing text. Kept simple and low-risk on purpose.
    replace_in_paragraph(
        paras[186],
        '[יש לשקול האם להגדיר "תקופת חסימה" שבמהלכה לא ניתן למכור מניות כלל]',
        "{% if lock_up_period_included %}תקופת חסימה: במשך {{ lock_up_period_months }} חודשים ממועד רישום החברה, לא יהיה בעל מניה רשאי להעביר את מניותיו, למעט העברה לקרובו או לחברה בשליטתו.{% endif %}",
    )
    # Note: transfer_extra_mechanisms (ROFO/Bring-Along/Tag-Along) is
    # deliberately NOT rendered here -- per its schema definition it's an
    # intent flag for follow-up legal drafting, not ready-made wording.

    insert_paragraph_before(paras[175], "{% if transfer_restriction_included %}", style="Normal")

    # transfer_extra_mechanisms is deliberately not rendered anywhere (see
    # note above), so this dedicated empty-bodied conditional exists solely
    # to anchor its lawyer-review comment at the end of the ROFR block, still
    # inside the transfer_restriction_included==true scope.
    p_extra_mechanisms = insert_paragraph_before(
        paras[187], "{% if transfer_extra_mechanisms %}{% endif %}", style="Normal"
    )
    wrap_inline_conditional_comment(
        p_extra_mechanisms, COMMENT_ID["transfer_extra_mechanisms"], "{% if transfer_extra_mechanisms %}"
    )

    p_transfer_else = insert_paragraph_before(paras[187], "{% else %}", style="Normal")
    insert_paragraph_before(paras[187], "9.1-9.3 (הגבלה על עבירות מניות) – לא נדרש.", style="Normal")
    p_transfer_endif = insert_paragraph_before(paras[187], "{% endif %}", style="Normal")
    append_comment_range_start(p_transfer_else, COMMENT_ID["transfer_restriction_included"])
    prepend_comment_range_end(p_transfer_endif, COMMENT_ID["transfer_restriction_included"])


def tag_chapter_8_share_pledges(paras):
    # p166: "...ולא נפרעו הסכומים תוך 14 (ארבעה עשר) יום [או מספר ימים אחר
    # שתקבע החברה] לאחר ההודעה." -- not gated by any boolean, just a
    # grace-period number.
    replace_in_paragraph(
        paras[166],
        "14 (ארבעה עשר) יום [או מספר ימים אחר שתקבע החברה]",
        "{{ pledge_payment_grace_days }} יום",
    )


def tag_chapter_7_call_forfeiture(paras):
    # Chapter 7 (call & forfeiture of shares) spans paragraphs 145 (heading)
    # through 162 (last operative clause, 7.13); chapter 8 starts at 164
    # (163 is an already-empty spacer paragraph). Per the fixed-numbering
    # strategy, the heading (145) always stays; only the body is gated, with
    # a "not applicable" fallback when the chapter is omitted -- this is the
    # reference pattern for every other whole-optional-chapter case still to
    # be tagged (ch.9, ch.22, ch.28, etc.).
    replace_in_paragraph(
        paras[147],
        "14 יום [או מספר ימים אחר שתקבע החברה]",
        "{{ call_notice_days }} ימים",
    )
    replace_in_paragraph(
        paras[156],
        "משלושים יום [או מספר ימים אחר שתקבע החברה]",
        "מ-{{ forfeiture_notice_days }} ימים",
    )

    insert_paragraph_before(paras[146], "{% if forfeiture_mechanism_included %}", style="Normal")
    insert_paragraph_before(paras[164], "{% else %}", style="Normal")
    insert_paragraph_before(paras[164], "לא נדרש.", style="Normal")
    insert_paragraph_before(paras[164], "{% endif %}", style="Normal")


def tag_chapter_11_transfer_shares(paras):
    # Chapter 11 heading (199), 11.1-11.2 (200-201) stay as-is (bracket refs
    # auto-stripped). p203-211 = the transfer-deed FORM: per design, its
    # per-transaction fields (transferor/transferee/consideration/share
    # numbers/dates) stay as literal blank lines for future manual
    # completion -- only company name and the par-value-dependent phrasing
    # are auto-filled, since those ARE known at drafting time.
    p204 = paras[204]
    replace_in_paragraph(
        p204,
        "[אם לחברה מניות בנות ערך נקוב – בנות ______ ש\"ח ערך נקוב כל אחת]",
        "{% if share_capital_par_value == 'par' %}בנות {{ share_par_value_amount }} ש\"ח ערך נקוב כל אחת{% endif %}",
    )
    replace_in_paragraph(
        p204,
        "_______________ [יש להשלים את שם החברה]",
        "{{ company_name }}",
    )
    # Remaining blanks (transferor/transferee name+address, consideration,
    # share numbers, dates, witnesses on 204-211) stay untouched by design.

    # p215: bracket note about folding ch.9's transfer-restriction
    # conditions into the board's approval discretion (11.5) -- no
    # ready-made wording in the source, so this is original boilerplate.
    replace_in_paragraph(
        paras[215],
        "[ניתן להוסיף בתקנה זו את תנאי ההגבלה על עבירות המניות שנקבעו, אם נקבעו, בתקנה 9.1 לעיל, ואת התקיימותם כתנאי לאישור הדירקטוריון להעברת מניה]",
        "{% if restate_transfer_conditions_in_deed %}תנאי ההגבלה על עבירות מניות שנקבעו בתקנה 9.1 לעיל, ככל שנקבעו, יהוו תנאי נוסף לאישור הדירקטוריון להעברת מניה.{% endif %}",
    )

    # p217 (11.6): notice period before the board's transfer decision.
    replace_in_paragraph(
        paras[217],
        "שלושה שבועות [או תקופת ומן אחרת שתקבע החברה]",
        "-{{ transfer_decision_notice_days }} ימים",
    )
    # p223 (11.12): response period after a beneficiary is asked to register/transfer.
    replace_in_paragraph(
        paras[223],
        "60 יום [או מספר ימים אחר שתקבע החברה]",
        "{{ transfer_response_days }} ימים",
    )
    # p224 (11.13): destruction-of-old-instruments period, appears twice.
    replace_all_in_paragraph(
        paras[224],
        "שלוש שנים [או תקופת זמן אחרת שתקבע החברה]",
        "{{ instrument_destruction_years }} שנים",
    )


def tag_chapter_14_organs(paras):
    # p255 ((ג) organ listing): CEO organ conditional (2nd global setting).
    replace_in_paragraph(
        paras[255],
        "(ג)   המנהל הכללי; [החברה, בהיותה חברה פרטית, אינה חייבת למנות מנהל כללי.  אם לא מונה מנהל כללי, תנוהל החברה בידי הדירקטוריון]",
        "{% if ceo_appointed %}(ג)   המנהל הכללי;{% else %}(ג)   החברה תנוהל בידי הדירקטוריון (לא ימונה מנהל כללי).{% endif %}",
    )
    # p256: additional-organs bracket note -> the actual optional addition.
    replace_in_paragraph(
        paras[256],
        '[ניתן להגדיר בתקנון אורגנים נוספים בחברה (למשל – יו"ר הדירקטוריון, סמנכ"ל כספים, מזכיר, חשב, יועץ משפטי) אשר החברה רואה את פעולתם בענין פלוני כפעולת החברה לאותו עניין]',
        "{% if additional_organs_defined %}{{ additional_organs_list }}{% endif %}",
    )
    wrap_inline_conditional_comment(
        paras[256], COMMENT_ID["additional_organs_list"], "{% if additional_organs_defined %}"
    )
    # p260 ((ג) CEO's powers reference): same CEO conditional.
    replace_in_paragraph(
        paras[260],
        "(ג)\tלמנהל הכללי [אם מונה] תהיינה הסמכויות המפורטות בתקנה 32 להלן.",
        "{% if ceo_appointed %}(ג)\tלמנהל הכללי תהיינה הסמכויות המפורטות בתקנה 32 להלן.{% endif %}",
    )
    # p261: veto-rights note duplicates the veto_rights_exist question
    # already asked in chapter 6 -- not asked twice, paragraph just removed.
    remove_paragraph(paras[261])
    # p262 (14.3, residual authority): default in the source text is the
    # board; substitute the chosen organ's name instead.
    replace_in_paragraph(
        paras[262],
        "דירקטוריון החברה רשאי יהיה להפעיל כל סמכות של החברה בחוק או בתקנון זה לאורגן אחר של החברה. [ניתן לקבוע אורגן אחר לצורך הפעלת הסמכות השיורית]",
        "{% if residual_authority_organ == 'general_meeting' %}האסיפה הכללית{% elif residual_authority_organ == 'ceo' %}המנהל הכללי{% else %}דירקטוריון החברה{% endif %} רשאי יהיה להפעיל כל סמכות של החברה בחוק או בתקנון זה לאורגן אחר של החברה.",
    )

    # p264-269 = the whole 14.4 (authority delegation/clawback) sub-section,
    # gated on authority_delegation_clause_included; within it, the two
    # clawback items ((א) general-meeting-from-any-organ, (ב)
    # board-from-CEO) are each further gated on their own booleans.
    replace_in_paragraph(
        paras[266],
        "ל_______________ [יש לפרט את האורגנים]",
        "ל-{{ authority_clawback_organ }}",
    )
    replace_in_paragraph(
        paras[266],
        "לעניין ____________ [יש לפרט רשימה של עניינים או לציין כי סמכות זו נתונה לכל עניין]",
        "לעניין {{ authority_clawback_matter }}",
    )
    replace_in_paragraph(paras[266], "למשך ____________.", "למשך {{ authority_clawback_duration }}.")

    replace_in_paragraph(
        paras[269],
        "ל__________________ [יש לפרט רשימה של עניינים]",
        "ל-{{ board_ceo_clawback_matter }}",
    )
    replace_in_paragraph(paras[269], "למשך ____________.", "למשך {{ board_ceo_clawback_duration }}.")

    p_clawback_if = insert_paragraph_before(paras[266], "{% if authority_clawback_included %}", style="Normal")
    p_clawback_endif = insert_paragraph_before(paras[267], "{% endif %}", style="Normal")
    append_comment_range_start(p_clawback_if, COMMENT_ID["authority_clawback_included"])
    prepend_comment_range_end(p_clawback_endif, COMMENT_ID["authority_clawback_included"])

    p_board_ceo_if = insert_paragraph_before(paras[269], "{% if board_ceo_clawback_included %}", style="Normal")
    p_board_ceo_endif = insert_paragraph_before(paras[270], "{% endif %}", style="Normal")
    append_comment_range_start(p_board_ceo_if, COMMENT_ID["board_ceo_clawback_included"])
    prepend_comment_range_end(p_board_ceo_endif, COMMENT_ID["board_ceo_clawback_included"])

    insert_paragraph_before(paras[264], "{% if authority_delegation_clause_included %}", style="Normal")
    insert_paragraph_before(paras[270], "{% endif %}", style="Normal")


def tag_chapter_15_general_meeting_powers(paras):
    # p275 (15.3): whether "setting the auditor's employment terms" is a
    # general-meeting power depends on auditor_fee_setter (ch.35).
    replace_in_paragraph(
        paras[275],
        "מינוי רואה-החשבון המבקר של החברה, הפסקת העסקתו וקביעת תנאי העסקתו;",
        "מינוי רואה-החשבון המבקר של החברה, הפסקת העסקתו{% if auditor_fee_setter == 'general_meeting' %} וקביעת תנאי העסקתו{% endif %};",
    )
    # p282 (15.7): director appointment is a general-meeting power unless
    # the company chose an entirely different appointment mechanism (ch.24).
    replace_in_paragraph(
        paras[282],
        "מינוי דירקטורים;",
        "{% if director_appointment_mechanism != 'other_mechanism' %}מינוי דירקטורים;{% endif %}",
    )
    # p284: additional-topics bracket note -> the actual optional addition.
    replace_in_paragraph(
        paras[284],
        "[החברה רשאית להוסיף נושאים שההחלטות בהם יתקבלו באסיפה הכללית. אולם, יש לזכור כי העברת סמכויות בתקנון לאסיפה הכללית, בנושאים בהם הוקנתה הסמכות בחוק לאורגן אחר, אפשרית רק אם הותנה על הקבוע בחוק בנוסח תקנה 14.4 לעיל, ועל-פי סעיף 50 לחוק. כמו כן, יש לזכור כי לא ניתן להתנות על הסמכויות המפורטת בתקנות משנה 15.1 עד 15.7 לעיל]",
        "{% if additional_general_meeting_topics %}{{ additional_general_meeting_topics }}{% endif %}",
    )
    wrap_inline_conditional_comment(
        paras[284], COMMENT_ID["additional_general_meeting_topics"], "{% if additional_general_meeting_topics %}"
    )


def tag_chapter_16_annual_meeting(paras):
    # p287 (16.1) always stays (base annual-meeting requirement). p288 is a
    # pure instruction introducing the waiver option (sweep-removed). p289
    # (16.2) IS the real waiver clause text (not bracketed in the source) --
    # gated on annual_meeting_waived. p290's consequence ("send financial
    # statements instead") is only stated inside a bracket note in the
    # source; since it's genuinely operative if the waiver is adopted, it's
    # authored here as a new sentence in the same gate rather than left to
    # the sweep (which would just delete it as drafting-note text).
    insert_paragraph_before(paras[289], "{% if annual_meeting_waived %}", style="Normal")
    insert_paragraph_before(
        paras[290],
        "החברה תשלח לבעלי המניות הרשומים במרשם בעלי המניות דוחות כספיים שנתיים, לא יאוחר מהמועד שבו היה עליה לכנס אסיפה שנתית אלמלא הוראה זו.",
        style="Normal",
    )
    insert_paragraph_before(paras[290], "{% endif %}", style="Normal")

    # p300: additional-annual-meeting-topics bracket note (after the 16.3
    # agenda items (א)-(ה)) -> the actual optional addition.
    replace_in_paragraph(
        paras[300],
        "[ניתן לקבוע נושאים נוספים אשר ידונו באסיפה השנתית]",
        "{% if additional_annual_meeting_topics %}{{ additional_annual_meeting_topics }}{% endif %}",
    )
    wrap_inline_conditional_comment(
        paras[300], COMMENT_ID["additional_annual_meeting_topics"], "{% if additional_annual_meeting_topics %}"
    )


def tag_chapter_18_notice(paras):
    # p312: custom meeting-notice-rules bracket -> actual optional addition.
    replace_in_paragraph(
        paras[312],
        "[סעיף 68 לחוק מאפשר לחברה לקבוע בתקנון הוראות שונות מהוראות תקנה 18.1]",
        "{% if custom_meeting_notice_rules %}{{ custom_meeting_notice_rules_text }}{% endif %}",
    )
    wrap_inline_conditional_comment(
        paras[312], COMMENT_ID["custom_meeting_notice_rules_text"], "{% if custom_meeting_notice_rules %}"
    )


def tag_chapter_19_quorum(paras):
    # Chapter 19's whole body (per its own note, paragraph ~324) doesn't
    # apply to a single-shareholder company -- gated with a fallback,
    # same pattern as ch.7/ch.9's optional-chapter handling.
    replace_in_paragraph(
        paras[316],
        "לפחות שני בעלי מניות שלהם 25% לפחות מזכויות ההצבעה, תוך מחצית השעה מן המועד שנקבע לפתיחת האסיפה.",
        "לפחות {{ quorum_shareholder_count }} בעלי מניות שלהם {{ quorum_voting_pct }}% לפחות מזכויות ההצבעה, תוך {{ quorum_grace_minutes }} דקות מן המועד שנקבע לפתיחת האסיפה.",
    )
    replace_in_paragraph(paras[317], "מחצית השעה", "{{ quorum_grace_minutes }} דקות")
    replace_in_paragraph(paras[318], "מחצית השעה", "{{ quorum_grace_minutes }} דקות")
    replace_in_paragraph(
        paras[323],
        "עשרים ואחד ימים [או למועד קצר יותר שיקבע על-ידי החברה בתקנון]",
        "{{ adjourned_meeting_notice_days }} ימים",
    )

    insert_paragraph_before(paras[316], "{% if not single_shareholder_company %}", style="Normal")
    insert_paragraph_before(paras[324], "{% else %}", style="Normal")
    insert_paragraph_before(paras[324], "לא רלוונטי לחברה בעלת בעל מניות יחיד.", style="Normal")
    insert_paragraph_before(paras[324], "{% endif %}", style="Normal")


def tag_chapter_20_chairperson(paras):
    # p327-328 = the "elected each time" default mode; p329's bracket note
    # describes the other structural alternatives -- replaced by a proper
    # 3-way branch. Whole chapter also doesn't apply to a single-shareholder
    # company (same note as ch.19), so it gets the same outer gate.
    insert_paragraph_before(paras[327], "{% if not single_shareholder_company %}", style="Normal")
    insert_paragraph_before(
        paras[327], "{% if general_meeting_chairperson_mode == 'elected_each_time' %}", style="Normal"
    )
    replace_in_paragraph(
        paras[328],
        "שייפתח על-ידי יושב-ראש הדירקטוריון [אם מונה יושב-ראש לדירקטוריון] או על-ידי דירקטור שהדירקטוריון הסמיך לעניין זה.",
        "שייפתח על-ידי יושב-ראש הדירקטוריון או על-ידי דירקטור שהדירקטוריון הסמיך לעניין זה.",
    )
    insert_paragraph_before(
        paras[329], "{% elif general_meeting_chairperson_mode == 'board_chair_doubles' %}", style="Normal"
    )
    insert_paragraph_before(
        paras[329],
        "יושב-ראש הדירקטוריון ישמש כיושב-ראש האסיפה הכללית בכל אסיפה, ללא צורך בבחירה נפרדת.",
        style="Normal",
    )
    insert_paragraph_before(paras[329], "{% else %}", style="Normal")
    insert_paragraph_before(
        paras[329],
        "אין צורך במינוי יושב-ראש לאסיפה הכללית; ניהול האסיפה ייעשה על-ידי דירקטור שהדירקטוריון הסמיך לעניין זה.",
        style="Normal",
    )
    insert_paragraph_before(paras[329], "{% endif %}", style="Normal")

    insert_paragraph_before(paras[330], "{% else %}", style="Normal")
    insert_paragraph_before(paras[330], "לא רלוונטי לחברה בעלת בעל מניות יחיד.", style="Normal")
    insert_paragraph_before(paras[330], "{% endif %}", style="Normal")


def tag_chapter_21_voting(paras):
    # p332 (21.1): proxy-voting and written-voting-mechanism references.
    replace_in_paragraph(
        paras[332],
        "בעל מניה יהיה רשאי להצביע בעצמו או באמצעות שלוח [אלא אם תקבע החברה בתקנון שבעל מניות רשאי להצביע בעצמו בלבד, (ראו סעיף 83(ב) לחוק)] וכן בכתב הצבעה לפי הוראות תקנה 22 שלהלן. [אם החליטה החברה לאמץ בתקנון את מנגנון ההחלטה בכתב]",
        "בעל מניה יהיה רשאי להצביע בעצמו{% if not prohibit_proxy_voting %} או באמצעות שלוח{% endif %}{% if written_voting_mechanism_adopted != 'none' %} וכן בכתב הצבעה לפי הוראות תקנה 22 שלהלן{% endif %}.",
    )
    # p336: proxy-deposit deadline.
    replace_in_paragraph(
        paras[336],
        "מ-______ [להשלים זמן] שעות",
        "מ-{{ proxy_deposit_hours }} שעות",
    )
    # p342: the proxy FORM itself -- same design as the ch.11 transfer deed:
    # per-use fields (appointer/proxy names, share count/class, meeting
    # type, dates) stay blank for future use; only the company name is
    # known at drafting time and auto-filled.
    replace_in_paragraph(
        paras[342],
        "בחברת ____________ בע״מ",
        "בחברת {{ company_name }} בע״מ",
    )

    # p335-345 (proxy-appointment mechanics: deposit deadline, multiple
    # proxies, the proxy form itself, and 21.6's validity rule) only make
    # sense if proxy voting is allowed at all -- gated as a block, otherwise
    # proxy_deposit_hours would render literally as "None" when prohibited.
    insert_paragraph_before(paras[335], "{% if not prohibit_proxy_voting %}", style="Normal")
    insert_paragraph_before(paras[346], "{% endif %}", style="Normal")

    # p347/348 (21.8, remote meetings): default allowed unless excluded.
    insert_paragraph_before(paras[347], "{% if not exclude_remote_meetings %}", style="Normal")
    insert_paragraph_before(paras[348], "{% else %}", style="Normal")
    insert_paragraph_before(paras[348], "האסיפה הכללית לא תהיה רשאית לקיים אסיפה באמצעי תקשורת.", style="Normal")
    insert_paragraph_before(paras[348], "{% endif %}", style="Normal")


def tag_chapter_22_written_voting(paras):
    # p351-355 are ALL ONE bracket note spanning 5 paragraphs (opens "["
    # in 351, only closes "]" at the end of 355) -- the per-paragraph sweep
    # can't strip a bracket spanning multiple paragraphs, so this is
    # replaced manually with our own operative conditional text instead of
    # the source's background explanation.
    replace_in_paragraph(
        paras[351],
        "[חוק החברות מחייב חברה ציבורית לאפשר לבעלי מניותיה להצביע באמצעות כתב הצבעה שבו יציין בעל מניה את אופן הצבעתו (להלן: ״כתב הצבעה״), בהחלטות בנושאים אלה:",
        "{% if written_voting_mechanism_adopted != 'none' %}האסיפה הכללית תאמץ מנגנון הצבעה בכתב {% if written_voting_mechanism_adopted == 'full' %}באופן מלא, ביחס לכלל הנושאים העומדים להחלטת האסיפה הכללית{% else %}באופן חלקי, ביחס לנושאים הבאים: {{ written_voting_topics }}{% endif %}.{% endif %}",
    )
    remove_paragraph(paras[352])
    remove_paragraph(paras[353])
    remove_paragraph(paras[354])
    remove_paragraph(paras[355])


def tag_chapter_23_decision_making(paras):
    # p358 (23.1): 3-way voting-method branch, done as a single in-place
    # replacement (not a multi-paragraph insert) since the "23.1 heading
    # prefix" and all three alternatives are short enough to fit in one
    # paragraph -- avoids an earlier mistake where splitting this across
    # inserted paragraphs left the "23.1..." prefix trailing AFTER the
    # operative sentence instead of before it.
    replace_in_paragraph(
        paras[358],
        "23.1\tהצבעה במנין קולות [סעיף 84 לחוק] – בכל אסיפה כללית תתקבל החלטה העומדת להצבעה, בדרך של מנין קולות.",
        "23.1\tהצבעה במנין קולות – {% if general_meeting_voting_method == 'standard' %}בכל אסיפה כללית תתקבל החלטה העומדת להצבעה, בדרך של מנין קולות.{% elif general_meeting_voting_method == 'show_of_hands' %}בכל אסיפה כללית תתקבל החלטה העומדת להצבעה, בדרך של הרמת ידיים (קול אחד לכל בעל מניות נוכח).{% else %}{{ general_meeting_voting_method_other_text }}{% endif %}",
    )
    wrap_inline_conditional_comment(
        paras[358], COMMENT_ID["general_meeting_voting_method_other_text"], "{% else %}"
    )

    # p360 (23.2): default-majority global setting.
    replace_in_paragraph(
        paras[360],
        "החלטות באסיפה הכללית יתקבלו ברוב רגיל.",
        "החלטות באסיפה הכללית יתקבלו {% if default_majority_type == 'ordinary' %}ברוב רגיל{% else %}ברוב של {{ default_majority_custom_pct }}%{% endif %}.",
    )


def tag_chapter_24_board(paras):
    # p365 (24.1): who sets the director count.
    replace_in_paragraph(
        paras[365],
        "מספר חברי הדירקטוריון ייקבע מידי פעם בפעם על-פי החלטה של האסיפה הכללית של החברה. [או קביעה אחרת, למשל – על-ידי דירקטוריון החברה]",
        "מספר חברי הדירקטוריון ייקבע מידי פעם בפעם על-פי החלטה של {% if director_count_setter == 'general_meeting' %}האסיפה הכללית של החברה{% else %}הדירקטוריון{% endif %}.",
    )
    # p366: max director count (source offers a digit blank and a
    # word-spelled-out blank for the same number; collapsed to one tag).
    replace_regex_in_paragraph(
        paras[366],
        r"_{3,}\s*\(_+\)",
        "{{ max_director_count }} ({{ max_director_count }})",
    )

    # p368 (24.2, annual-meeting appointment, default) vs p370 (24.3, board
    # appoints, alternative) -- director_appointment_mechanism. p369's
    # bracket sits between them and is swept away either way.
    insert_paragraph_before(paras[368], "{% if director_appointment_mechanism == 'annual_meeting_only' %}", style="Normal")
    p_mechanism_else = insert_paragraph_before(paras[370], "{% else %}", style="Normal")
    insert_paragraph_before(paras[371], "{{ director_appointment_mechanism_details }}", style="Normal")
    p_mechanism_endif = insert_paragraph_before(paras[371], "{% endif %}", style="Normal")
    append_comment_range_start(p_mechanism_else, COMMENT_ID["director_appointment_mechanism_details"])
    prepend_comment_range_end(p_mechanism_endif, COMMENT_ID["director_appointment_mechanism_details"])

    # p371 (24.4, candidate-nomination-notice rule): optional procedural
    # clause -- see the note in schema/source/24_board.yaml re: this
    # question's label being about THIS clause, not a "deferred
    # appointment" concept as originally mis-titled during Phase 1.
    insert_paragraph_before(paras[371], "{% if deferred_director_appointment_clause_included %}", style="Normal")
    insert_paragraph_before(paras[372], "{% endif %}", style="Normal")

    # p374 (24.6) + p375-377 (mechanics that only matter if corporate
    # entities can serve as directors at all).
    replace_in_paragraph(
        paras[374],
        "תאגיד יהיה כשיר לכהן כדירקטור. [תאגיד כשיר לכהן כדירקטור בחברה – אלא אם נקבע בתקנון במפורש אחרת]",
        "{% if corporate_entity_as_director_allowed %}תאגיד יהיה כשיר לכהן כדירקטור.{% else %}תאגיד לא יהיה כשיר לכהן כדירקטור.{% endif %}",
    )
    insert_paragraph_before(paras[375], "{% if corporate_entity_as_director_allowed %}", style="Normal")
    insert_paragraph_before(paras[378], "{% endif %}", style="Normal")

    # p380/381: director-dismissal mechanism.
    insert_paragraph_before(paras[380], "{% if director_dismissal_mechanism == 'appointer_only' %}", style="Normal")
    insert_paragraph_before(paras[382], "{% else %}", style="Normal")
    insert_paragraph_before(
        paras[382],
        "הדירקטוריון רשאי לפטר גם דירקטורים שלא הוא מינה, בנוסף למי שמינה אותם.",
        style="Normal",
    )
    insert_paragraph_before(paras[382], "{% endif %}", style="Normal")

    # p390-391 ((ח), absence-based termination): two blanks + optional gate.
    replace_in_paragraph(paras[390], "מ-____ [להשלים מספר]", "מ-{{ absence_consecutive_meetings }}")
    replace_in_paragraph(paras[391], "מ- ______ [להשלים מספר]", "מ-{{ absence_meetings_per_year }}")
    insert_paragraph_before(paras[390], "{% if absence_termination_included %}", style="Normal")
    insert_paragraph_before(paras[392], "{% endif %}", style="Normal")

    # p400: alternative vacancy-filling mechanism.
    replace_in_paragraph(
        paras[400],
        "ירד מספרם מתחת למספר המינימלי יהיו חברי הדירקטוריון רשאים, בהחלטה חתומה על-ידי כל חברי הדירקטוריון, למנות דירקטור נוסף או דירקטורים נוספים כדי להשלים את המניין החוקי של חברי הדירקטוריון כאמור בתקנה 24.1 לעיל. [אפשרות אחרת היא לקבוע שבמקרה כזה יהיה הדירקטוריון רשאי לכנס אסיפה כללית מיוחדת לשם מינוי דירקטורים נוספים]",
        "{% if not board_may_convene_meeting_to_fill_vacancies %}ירד מספרם מתחת למספר המינימלי יהיו חברי הדירקטוריון רשאים, בהחלטה חתומה על-ידי כל חברי הדירקטוריון, למנות דירקטור נוסף או דירקטורים נוספים כדי להשלים את המניין החוקי של חברי הדירקטוריון כאמור בתקנה 24.1 לעיל.{% else %}ירד מספרם מתחת למספר המינימלי, יהיה הדירקטוריון רשאי לכנס אסיפה כללית מיוחדת לשם מינוי דירקטורים נוספים.{% endif %}",
    )

    # p402-408 (24.17, alternate directors): whole mechanism optional.
    insert_paragraph_before(paras[402], "{% if alternate_directors_allowed %}", style="Normal")
    insert_paragraph_before(paras[409], "{% endif %}", style="Normal")


def tag_chapter_26_board_powers(paras):
    # p415's bracket (suggesting the short-form alternative) is
    # self-contained and auto-swept; the actual short-form text is authored
    # fresh in the 'generic' branch below rather than extracted from it.
    replace_in_paragraph(
        paras[416],
        '[בנוסף לנושאים המפורטים בתקנה זו, ניתן להוסיף נושאים נוספים שיוגדרו באופן מפורש כחלק מסמכויות הדירקטוריון, כמו כן, החברה יכולה להקנות לדירקטוריון את סמכויות המנהל הכללי אם לא מינתה מנהל כללי לחברה; יש לזכור שלדירקטוריון מוקנית "הסמכות השיורית" – סעיף 49 לחוק]',
        "{% if additional_board_topics %}{{ additional_board_topics }}{% endif %}{% if not ceo_appointed and board_granted_ceo_powers %} לדירקטוריון תהיינה גם סמכויות המנהל הכללי.{% endif %}",
    )
    wrap_inline_conditional_comment(paras[416], COMMENT_ID["additional_board_topics"], "{% if additional_board_topics %}")
    replace_in_paragraph(
        paras[424],
        "ימנה ויפטר את המנהל הכללי [אלא אם החליטה החברה שלא ימונה בה מנהל כללי, או אם הוענקה הסמכות למינוי ולפיטורי המנהל הכללי באופן אחר בתקנון על-פי חופש ההתנאה הקבוע לענין זה בסעיף 250 לחוק];",
        "{% if ceo_appointed %}ימנה ויפטר את המנהל הכללי;{% endif %}",
    )
    replace_in_paragraph(
        paras[427],
        'רשאי להחליט על חלוקת דיבידנד ורכישת מניות החברה על-ידי החברה כאמור בחוק; [חוק החברות קובע שלוש דרכים לאישור "חלוקה" שבכל אחת מהן יש לקבל את אישורו ו/או המלצתו של הדירקטוריון ראו סעיף 307 לחוק. ההוראה המופיעה כאן הינה ההוראה המקובלת, עם זאת ניתן לאמץ כל אחת משתי הדרכים הנוספות הקבועות בסעיף האמור].',
        "{% if dividend_approval_mechanism == 'board' %}רשאי להחליט על חלוקת דיבידנד ורכישת מניות החברה על-ידי החברה כאמור בחוק;{% endif %}",
    )
    # p417-428 (the detailed powers list) only shown if the company chose
    # the detailed style; otherwise a single generic sentence replaces it.
    insert_paragraph_before(paras[417], "{% if board_powers_clause_style == 'generic' %}", style="Normal")
    insert_paragraph_before(paras[417], "לדירקטוריון יש את הסמכויות והתפקידים על-פי חוק החברות.", style="Normal")
    insert_paragraph_before(paras[417], "{% else %}", style="Normal")
    insert_paragraph_before(paras[429], "{% endif %}", style="Normal")


def tag_chapter_28_board_chair(paras):
    replace_in_paragraph(
        paras[433],
        "[בחברה פרטית אין חובה למנות יושב-ראש לדירקטוריון]",
        "",
    )
    insert_paragraph_before(paras[433], "{% if board_chair_included %}", style="Normal")
    insert_paragraph_before(
        paras[434],
        "{% if board_chair_selector == 'general_meeting' %}לחלופין, האסיפה הכללית תבחר את יושב-ראש הדירקטוריון.{% endif %}{% if board_chair_term_limit_years %} תקופת כהונתו לא תעלה על {{ board_chair_term_limit_years }} שנים.{% endif %}",
        style="Normal",
    )
    insert_paragraph_before(paras[434], "{% else %}", style="Normal")
    insert_paragraph_before(paras[436], "{% endif %}", style="Normal")


def tag_chapter_29_convening_board(paras):
    replace_in_paragraph(paras[440], "שני דירקטורים;", "{{ convene_meeting_min_directors }} דירקטורים;")
    replace_in_paragraph(
        paras[444],
        "14 ימים [ניתן לקבוע מספר ימים אחר]",
        "{{ no_meeting_convened_deadline_days }} ימים",
    )
    replace_in_paragraph(
        paras[445],
        "הודעה על ישיבת דירקטוריון תימסר לכל חברי הדירקטוריון זמן סביר לפני מועד הישיבה.",
        "הודעה על ישיבת דירקטוריון תימסר לכל חברי הדירקטוריון לא פחות מ-{{ board_meeting_advance_notice_hours }} שעות לפני מועד הישיבה.",
    )
    replace_in_paragraph(
        paras[448],
        "[ניתן לקבוע הוראות שונות לעניין זה, לרבות לעניין הפירוט הסביר הנדרש]",
        "{% if custom_board_notice_detail_rules %}{{ custom_board_notice_detail_rules_text }}{% endif %}",
    )
    wrap_inline_conditional_comment(
        paras[448], COMMENT_ID["custom_board_notice_detail_rules_text"], "{% if custom_board_notice_detail_rules %}"
    )
    # p449 (allowed, default) vs p452 (prohibited -- already written as-is
    # in the source, no need to author new text for that branch). p451's
    # "29.8" numeral actually labels p452, not itself -- its own text is
    # otherwise a fully-bracketed note, so moving the label onto p452 and
    # removing p451 avoids a stray "29.8" line leaking into the "allowed"
    # branch (p451 would otherwise survive the sweep as a non-empty
    # leftover, since only ITS bracket portion would be stripped).
    remove_paragraph(paras[451])
    replace_in_paragraph(paras[452], "הדירקטוריון לא יהיה רשאי", "29.8\tהדירקטוריון לא יהיה רשאי")
    insert_paragraph_before(paras[449], "{% if board_meeting_no_notice_if_unanimous_consent_allowed %}", style="Normal")
    insert_paragraph_before(paras[452], "{% else %}", style="Normal")
    insert_paragraph_before(paras[453], "{% endif %}", style="Normal")


def tag_chapter_30_board_meetings(paras):
    replace_in_paragraph(
        paras[458],
        "הדירקטוריון רשאי לקיים ישיבות באמצעות שימוש בכל אמצעי תקשורת, ובלבד שכל הדירקטורים המשתתפים יכולים לשמוע זה את זה בו בזמן. [האפשרות לקיום ישיבות כאמור בתקנה זו תתקיים אלא אם היא נשללה במפורש בתקנון]",
        "{% if not remote_board_meetings_excluded %}הדירקטוריון רשאי לקיים ישיבות באמצעות שימוש בכל אמצעי תקשורת, ובלבד שכל הדירקטורים המשתתפים יכולים לשמוע זה את זה בו בזמן.{% else %}הדירקטוריון לא יהיה רשאי לקיים ישיבות באמצעי תקשורת.{% endif %}",
    )
    replace_in_paragraph(
        paras[459],
        "הדירקטוריון רשאי לקבל החלטות אף ללא התכנסות בפועל, ובלבד שכל הדירקטורים הזכאים להשתתף בדיון ולהצביע בענין שהובא להחלטה הסכימו לכך.",
        "{% if not written_board_resolutions_excluded %}הדירקטוריון רשאי לקבל החלטות אף ללא התכנסות בפועל, ובלבד שכל הדירקטורים הזכאים להשתתף בדיון ולהצביע בענין שהובא להחלטה הסכימו לכך.{% else %}הדירקטוריון לא יהיה רשאי לקבל החלטות ללא התכנסות בפועל.{% endif %}",
    )
    replace_in_paragraph(
        paras[462],
        "[ניתן לקבוע הוראה אחרת לעניין פרוטוקול הדיון, כגון הוראה על-פיה יצרף יושב הראש את חתימתו לפרוטוקול וכי דין פרוטוקול חתום כאמור יהיה כדין פרוטוקול של ישיבה שנתקיימה כרגיל]",
        "{% if board_minutes_custom_rules %}{{ board_minutes_custom_rules_text }}{% endif %}",
    )
    wrap_inline_conditional_comment(
        paras[462], COMMENT_ID["board_minutes_custom_rules_text"], "{% if board_minutes_custom_rules %}"
    )
    replace_in_paragraph(
        paras[463],
        "המניין החוקי לפתיחת ישיבת דירקטוריון יהיה רוב חברי הדירקטוריון.",
        "{% if board_quorum_mode == 'majority_present' %}המניין החוקי לפתיחת ישיבת דירקטוריון יהיה רוב חברי הדירקטוריון.{% else %}המניין החוקי לפתיחת ישיבת דירקטוריון יחייב את נוכחותם של: {{ board_quorum_specific_directors_text }}.{% endif %}",
    )


def tag_chapter_31_board_voting(paras):
    replace_in_paragraph(
        paras[467],
        "בהצבעה בדירקטוריון יהיה קול אחד לכל דירקטור.",
        "{% if board_voting_method == 'one_per_director' %}בהצבעה בדירקטוריון יהיה קול אחד לכל דירקטור.{% else %}בהצבעה בדירקטוריון יהיה משקל קולו של דירקטור כשיעור החזקות בעל המניות שמינה אותו.{% endif %}",
    )
    replace_in_paragraph(
        paras[469],
        "החלטות בדירקטוריון תתקבלנה ברוב רגיל; היו הקולות שקולים יהיה ליושב-ראש הדירקטוריון קול נוסף.",
        "החלטות בדירקטוריון תתקבלנה ברוב רגיל.{% if not board_chair_casting_vote_excluded %} היו הקולות שקולים יהיה ליושב-ראש הדירקטוריון קול נוסף.{% endif %}",
    )


def tag_chapter_32_board_committees(paras):
    replace_in_paragraph(
        paras[479],
        "[ניתן למנות ועדות ביקורת שתפקידן לייעץ או להמליץ לדירקטוריון ואפשר שיכהנו בהן גם מי שאינם חברי דירקטוריון – אלא אם הדבר נאסר בתקנון – סעיף 110(ג) לחוק]",
        "{% if non_board_committee_members_prohibited %}לא ניתן למנות מי שאינם חברי דירקטוריון לוועדות הדירקטוריון.{% endif %}",
    )
    replace_in_paragraph(
        paras[480],
        "החלטה שהתקבלה או פעולה שנעשתה בוועדת דירקטוריון, כמוה כהחלטה שהתקבלה או פעולה שנעשתה בדירקטוריון.",
        "{% if not committee_decisions_advisory_only %}החלטה שהתקבלה או פעולה שנעשתה בוועדת דירקטוריון, כמוה כהחלטה שהתקבלה או פעולה שנעשתה בדירקטוריון.{% else %}ועדת דירקטוריון אינה מוסמכת לקבל החלטות מחייבות, אלא רק למסור המלצות לדירקטוריון.{% endif %}",
    )
    replace_in_paragraph(
        paras[488],
        "מינוי דירקטורים;",
        "{% if director_appointment_mechanism != 'annual_meeting_only' %}מינוי דירקטורים;{% endif %}",
    )
    replace_in_paragraph(
        paras[495],
        "[לא ניתן להתנות על הנושאים המפורטים לעיל, אולם החברה רשאית לקבוע בתקנון נושאים נוספים שאינם ניתנים להאצלה – סעיף 112(ב) לחוק]",
        "{% if additional_non_delegable_topics %}{{ additional_non_delegable_topics }}{% endif %}",
    )
    wrap_inline_conditional_comment(
        paras[495], COMMENT_ID["additional_non_delegable_topics"], "{% if additional_non_delegable_topics %}"
    )


def tag_chapter_33_ceo(paras):
    replace_in_paragraph(
        paras[499],
        "החברה רשאית למנות מנהל כללי, ורשאית היא למנות יותר ממנהל כללי אחד. המנהל הכללי ימונה ויפוטר בידי הדירקטוריון.",
        "החברה רשאית למנות מנהל כללי, ורשאית היא למנות יותר ממנהל כללי אחד. {% if ceo_appointment_mechanism == 'board_appoints' %}המנהל הכללי ימונה ויפוטר בידי הדירקטוריון.{% else %}{{ ceo_appointment_mechanism_details }}{% endif %}",
    )
    wrap_inline_conditional_comment(paras[499], COMMENT_ID["ceo_appointment_mechanism_details"], "{% else %}")
    # p507's bracket (additional officer roles) is not duplicated here --
    # already covered by additional_organs_list (ch.14) -- left to the sweep.

    # New clause 33.8 (no source wording -- authored fresh, per the
    # "no ready-made source wording" pattern documented in this file's
    # module docstring): who appoints/dismisses the company's officers
    # other than the CEO -- the board, or the CEO.
    insert_paragraph_before(
        paras[508],
        "33.8.\t{% if officer_appointment_mechanism == 'board_appoints' %}מינוי נושאי משרה בחברה, פרט למנהל הכללי, ופיטוריהם ייעשו בידי הדירקטוריון.{% else %}מינוי נושאי משרה בחברה, פרט למנהל הכללי, ופיטוריהם ייעשו בידי המנהל הכללי.{% endif %}",
        style="Normal",
    )

    p_ceo_if = insert_paragraph_before(paras[499], "{% if ceo_appointed %}", style="Normal")
    p_ceo_else = insert_paragraph_before(paras[508], "{% else %}", style="Normal")
    insert_paragraph_before(paras[508], "לא נדרש.", style="Normal")
    insert_paragraph_before(paras[508], "{% endif %}", style="Normal")
    # Flags the template's single-CEO assumption; spans the whole CEO
    # section since the caveat (co-CEOs need bespoke legal drafting) applies
    # to the section as a whole, not one sentence within it.
    append_comment_range_start(p_ceo_if, COMMENT_ID["ceo_appointed"])
    prepend_comment_range_end(p_ceo_else, COMMENT_ID["ceo_appointed"])


def tag_chapter_34_exemption_indemnification(paras):
    # 34.1 (exemption from liability): whole sub-section gated, blanks
    # (513-515) stay literally blank per design (real legal drafting, not
    # collected via free text -- see schema/source/34_exemption_indemnification.yaml).
    p_exemption_if = insert_paragraph_before(paras[510], "{% if exemption_from_liability_included %}", style="Normal")
    p_exemption_endif = insert_paragraph_before(paras[516], "{% endif %}", style="Normal")
    append_comment_range_start(p_exemption_if, COMMENT_ID["exemption_from_liability_included"])
    prepend_comment_range_end(p_exemption_endif, COMMENT_ID["exemption_from_liability_included"])

    # 34.3 (indemnification): the source mixes the "advance" and
    # "retroactive" mechanisms together in a complex, cross-referencing way
    # that's hard to cleanly split without rewriting the underlying legal
    # text -- gated as one bundle on whether either mechanism was chosen,
    # rather than risking a mis-split of a complex clause.
    insert_paragraph_before(paras[521], "{% if indemnification_mechanism %}", style="Normal")
    insert_paragraph_before(paras[536], "{% endif %}", style="Normal")


def tag_chapter_35_auditor(paras):
    replace_in_paragraph(
        paras[543],
        "[ניתן לקבוע מינוי לתקופה של עד שלוש שנים רצופות]",
        "{% if auditor_multi_year_appointment_allowed %}ניתן למנות רואה-חשבון מבקר לתקופה של עד שלוש שנים רצופות.{% endif %}",
    )


def tag_chapter_36_dividends(paras):
    # p554-557 ((א)-(ד)): the 4 dividend-approval-mechanism alternatives.
    insert_paragraph_before(paras[554], "{% if dividend_approval_mechanism == 'board' %}", style="Normal")
    insert_paragraph_before(paras[555], "{% elif dividend_approval_mechanism == 'general_meeting_bound_by_board' %}", style="Normal")
    insert_paragraph_before(paras[556], "{% elif dividend_approval_mechanism == 'board_after_meeting_sets_cap' %}", style="Normal")
    insert_paragraph_before(paras[557], "{% else %}", style="Normal")
    insert_paragraph_before(paras[558], "{% endif %}", style="Normal")

    replace_in_paragraph(
        paras[560],
        "דיבידנד שתשלומו לא נדרש תוך תקופה של [להשלים מספר] שנים מיום ההחלטה על חלוקתו יראו את הזכאי לו כמוותר עליו והוא יחזור לבעלות החברה. [חברה רשאית להתחייב בתקנונה או בחוזה נפרד שלא לבצע חלוקת דיבידנד או לקבוע הגבלות על חלוקת דיבידנד]",
        "דיבידנד שתשלומו לא נדרש תוך תקופה של {{ dividend_forfeiture_years }} שנים מיום ההחלטה על חלוקתו יראו את הזכאי לו כמוותר עליו והוא יחזור לבעלות החברה.{% if dividend_further_restrictions %} {{ dividend_further_restrictions }}{% endif %}",
    )
    wrap_inline_conditional_comment(
        paras[560], COMMENT_ID["dividend_further_restrictions"], "{% if dividend_further_restrictions %}"
    )


def tag_chapter_38_merger(paras):
    replace_in_paragraph(
        paras[568],
        "[החברה רשאית, על-פי סעיף 324, להתחייב בתקנונה להימנע מביצוע מיזוג או להתנות את ביצוע המיזוג בתנאים]",
        "{% if merger_restriction_included %}{{ merger_restriction_text }}{% endif %}",
    )
    wrap_inline_conditional_comment(paras[568], COMMENT_ID["merger_restriction_text"], "{% if merger_restriction_included %}")
    replace_in_paragraph(
        paras[569],
        "80% מן המניות העומדות להעברה [ניתן לקבוע בתקנון שיעור אחר]",
        "{{ squeeze_out_threshold_pct }}% מן המניות העומדות להעברה",
    )


def tag_chapter_39_donations(paras):
    replace_in_paragraph(
        paras[574],
        "עד __________ש׳׳ח לשנת מס למטרה ראויה [אין חובה לציין סכום, ניתן לציין ׳׳סכום סביר״ בלבד]",
        "עד {% if donation_cap_type == 'fixed_amount' %}{{ donation_cap_amount }} ש׳׳ח{% else %}סכום סביר{% endif %} לשנת מס למטרה ראויה",
    )
    replace_in_paragraph(
        paras[575],
        "[ניתן להעניק את הסמכות לאורגן אחר של החברה, או לפצלה לעניין הביצוע ולעניין קביעת הסכום]",
        "{% if donation_approval_organ == 'general_meeting' %}הסמכות לאישור תרומות וקביעת סכומן נתונה לאסיפה הכללית.{% elif donation_approval_organ == 'split' %}{{ donation_approval_split_text }}{% endif %}",
    )


def tag_chapter_40_minutes(paras):
    replace_in_paragraph(
        paras[579],
        '[במקום תקנה זו ניתן לקבוע תקנה מפורטת יותר הקובעת מנגנון אחר לניהול פרוטוקולים (הקלטת ישיבות, סטנוגרמה, הקלטת וידאו וכיו"ב)]',
        "{% if minutes_mechanism_custom %}{{ minutes_mechanism_custom_text }}{% endif %}",
    )
    wrap_inline_conditional_comment(
        paras[579], COMMENT_ID["minutes_mechanism_custom_text"], "{% if minutes_mechanism_custom %}"
    )
    # p586's bracket (special-company applicability note) is UI-only per its
    # schema definition (type: note, warning_only) -- never sent to the
    # generator, so the sweep simply removing this bracket is correct.


def tag_chapter_41_shareholder_register(paras):
    replace_in_paragraph(
        paras[590],
        "[על-פי הוראות החוק, על חברה לקיים מרשם בעלי מניות, אשר יהיה פתוח לעיון בעלי המניות. הפרטים המופיעים בתקנה 41.1 חייבים להירשם במרשם בעלי המניות וניתן להוסיף פרטים נוספים שייקבעו בתקנון כפרטים מהותיים לרישום במרשם בעלי המניות של החברה]",
        "{% if additional_registry_fields %}{{ additional_registry_fields }}{% endif %}",
    )


def tag_chapter_42_notices(paras):
    # p609-614 ((א)-(ד)): the 4 notice channels, each gated on being
    # selected in the notice_channels multiselect.
    replace_in_paragraph(paras[609], "תוך 72 שעות", "תוך {{ notice_domestic_hours }} שעות")
    replace_in_paragraph(paras[609], "תוך 10 ימים", "תוך {{ notice_foreign_days }} ימים")
    insert_paragraph_before(paras[609], "{% if notice_channels is defined and 'mail' in notice_channels %}", style="Normal")
    insert_paragraph_before(paras[611], "{% endif %}", style="Normal")
    insert_paragraph_before(paras[611], "{% if notice_channels is defined and 'newspaper' in notice_channels %}", style="Normal")
    insert_paragraph_before(paras[612], "{% endif %}", style="Normal")
    insert_paragraph_before(paras[612], "{% if notice_channels is defined and 'fax' in notice_channels %}", style="Normal")
    insert_paragraph_before(paras[614], "{% endif %}", style="Normal")
    insert_paragraph_before(paras[614], "{% if notice_channels is defined and 'email' in notice_channels %}", style="Normal")
    insert_paragraph_before(paras[615], "{% endif %}", style="Normal")


def tag_chapter_43_amendment(paras):
    replace_in_paragraph(
        paras[620],
        "[ניתן לקבוע כי דרוש רוב אחר לשינוי התקנון בכללותו או רוב שונה לגבי תקנות ספציפיות. אם הון המניות בחברה מחולק לסוגים, אין לעשות שינוי בתקנון שיפגע בזכויותיו של סוג מניות ללא אישור אסיפת אותו סוג, וזאת אלא אם כן נקבעה תקנה ספציפית המאפשרת לעשות פעולה מעין זו. שינוי התקנון תקף מיום קבלת ההחלטה על-כך בחברה או במועד מאוחר יותר שקבעה החברה בהחלטתה, אך להחלטות על שינוי שם החברה וכן שינוי מטרות החברה יהיה תוקף רק לאחר רישומן על-ידי רשם החברות]",
        "שינוי התקנון תקף מיום קבלת ההחלטה על-כך בחברה או במועד מאוחר יותר שקבעה החברה בהחלטתה, אך להחלטות על שינוי שם החברה וכן שינוי מטרות החברה יהיה תוקף רק לאחר רישומן על-ידי רשם החברות.{% if amendment_majority_type == 'custom' %} שינוי תקנון זה טעון רוב של {{ amendment_majority_custom_pct }}%.{% endif %}",
    )
    replace_in_paragraph(
        paras[621],
        "[ניתן להכפיף שינוי תקנון להסכם חיצוני – סעיף 22 לחוק]",
        "{% if amendment_subject_to_external_agreement %}שינוי תקנון זה כפוף להוראות {{ amendment_external_agreement_reference }}.{% endif %}",
    )
    wrap_inline_conditional_comment(
        paras[621],
        COMMENT_ID["amendment_external_agreement_reference"],
        "{% if amendment_subject_to_external_agreement %}",
    )


def tag_chapter_12_13_rights_obligations(paras):
    replace_in_paragraph(
        paras[239],
        "[אפשר להוסיף זכויות של בעלי מניות בחברה – סעיף 183 לחוק]",
        "{% if additional_shareholder_rights %}{{ additional_shareholder_rights }}{% endif %}",
    )
    wrap_inline_conditional_comment(
        paras[239], COMMENT_ID["additional_shareholder_rights"], "{% if additional_shareholder_rights %}"
    )
    replace_in_paragraph(
        paras[249],
        "[אפשר להוסיף חובות של בעלי מניות בחברה – סעיף 183 לחוק]",
        "{% if additional_shareholder_obligations %}{{ additional_shareholder_obligations }}{% endif %}",
    )
    wrap_inline_conditional_comment(
        paras[249], COMMENT_ID["additional_shareholder_obligations"], "{% if additional_shareholder_obligations %}"
    )


def fix_chapter_10_heading_typo(paras):
    # Chapter 10 has no customization points of its own, but its heading's
    # legal-reference bracket is malformed in the source (closes with ")"
    # instead of "]": "...לחוק)"), so the generic bracket-stripping sweep
    # (which requires a matching "]") doesn't catch it. One-off manual fix.
    replace_in_paragraph(paras[191], " [סעיפים  179 ,178 ו -295 לחוק)", "")


def tag_chapter_44_signature_table(document):
    # docxtpl's table-row-repeat mechanism ({%tr ...%}) strips the ENTIRE
    # <w:tr> containing a {%tr %} tag down to just the bare Jinja control
    # tag -- so "for" and "endfor" each need their OWN dedicated row (whose
    # whole row XML disappears, leaving just "{% for %}"/"{% endfor %}" as
    # loose text), with the actual repeatable content living in a separate,
    # untagged row in between (which Jinja's normal for-loop then clones
    # once per founder, since it's plain XML text sitting between the two
    # control tags). Putting all three (for/content/endfor) in a single row,
    # as an initial attempt did, breaks: the row-stripping regex greedily
    # consumes the whole <w:tr>...</w:tr>, discarding the endfor tag and the
    # field placeholders along with it.
    #
    # row0 = header (unchanged). The table's 3 originally-blank rows become:
    # row1 = for-row, row2 = the repeated content row, row3 = endfor-row.
    table = document.tables[0]
    rows = table.rows

    rows[1].cells[0].paragraphs[0].add_run("{%tr for founder in founders %}")

    content_cells = rows[2].cells
    # Column order in the XML (col0..col5) = signature, share_count,
    # share_class, id_number, address, name (see docs/recon_report.md item 119).
    content_cells[1].paragraphs[0].add_run("{{ founder.share_count }}")
    content_cells[2].paragraphs[0].add_run("{{ founder.share_class }}")
    content_cells[3].paragraphs[0].add_run("{{ founder.id_number }}")
    content_cells[4].paragraphs[0].add_run("{{ founder.address }}")
    content_cells[5].paragraphs[0].add_run("{{ founder.name }}")

    rows[3].cells[0].paragraphs[0].add_run("{%tr endfor %}")


def main():
    # Diagnostics below include Hebrew clause text; the default Windows
    # console encoding (cp1252) can't represent it.
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    document = docx.Document(SOURCE_DOCX)
    paras = document.paragraphs

    tag_chapter_2(paras)
    tag_chapter_3_purpose(paras)
    tag_chapter_4_capital_amount(paras)
    tag_chapter_5_liability(paras)
    tag_chapter_6_capital_changes(paras)
    tag_chapter_7_call_forfeiture(paras)
    tag_chapter_8_share_pledges(paras)
    tag_chapter_9_transfer_restriction(paras)
    fix_chapter_10_heading_typo(paras)
    tag_chapter_11_transfer_shares(paras)
    tag_chapter_12_13_rights_obligations(paras)
    tag_chapter_14_organs(paras)
    tag_chapter_15_general_meeting_powers(paras)
    tag_chapter_16_annual_meeting(paras)
    tag_chapter_24_board(paras)
    tag_chapter_26_board_powers(paras)
    tag_chapter_28_board_chair(paras)
    tag_chapter_29_convening_board(paras)
    tag_chapter_30_board_meetings(paras)
    tag_chapter_31_board_voting(paras)
    tag_chapter_32_board_committees(paras)
    tag_chapter_33_ceo(paras)
    tag_chapter_34_exemption_indemnification(paras)
    tag_chapter_35_auditor(paras)
    tag_chapter_36_dividends(paras)
    tag_chapter_38_merger(paras)
    tag_chapter_39_donations(paras)
    tag_chapter_40_minutes(paras)
    tag_chapter_41_shareholder_register(paras)
    tag_chapter_42_notices(paras)
    tag_chapter_43_amendment(paras)
    tag_chapter_18_notice(paras)
    tag_chapter_19_quorum(paras)
    tag_chapter_20_chairperson(paras)
    tag_chapter_21_voting(paras)
    tag_chapter_22_written_voting(paras)
    tag_chapter_23_decision_making(paras)
    tag_chapter_44_signature_table(document)

    # Safety-net pass: strips every remaining "[...]" bracket note (legal
    # refs / drafting instructions -- UI-only, never in the final docx) and
    # every remaining stray blank across the WHOLE document, including the
    # ~40 chapters not yet individually tagged. Their conditional logic
    # isn't wired up yet, but this guarantees no raw bracket junk or
    # leftover fill-in-the-blank lines leak into a generated document.
    strip_brackets_and_blanks_everywhere(document)

    # Cover title / drafting-notes block / footers -- these live in textboxes
    # and separate footer parts, outside everything above (including the
    # sweep), so they're handled last and separately. See front_matter.py.
    titles, notes = tag_cover_and_notes(document)
    footers = tag_footers(document)
    if titles < 2 or notes < 2:
        raise SystemExit(
            f"front matter: expected 2 copies each of the cover title and notes block "
            f"(mc:Choice + mc:Fallback), found titles={titles} notes={notes}"
        )
    print(f"front matter: {titles} cover title(s), {notes} notes block(s), {footers} footer line(s)")

    # Internal clause references ("תקנה 24.1") -> real Word hyperlinks. Runs
    # after the bracket sweep so stripped "[סעיפים 94 עד 96 לחוק]" citations
    # can't be mistaken for clause references. See cross_references.py.
    numbering_root = document.part.numbering_part.element
    index_size, linked, missing, conditional = apply_cross_references(document, numbering_root)
    print(f"cross-references: {index_size} clauses indexed, {linked} reference(s) linked")
    if conditional:
        print(f"  {len(set(conditional))} reference(s) left as plain text -- target clause is "
              f"optional, so a link could point at a clause this document omits:")
        for number, context in sorted(set(conditional)):
            print(f"    תקנה {number}  in: {context.strip()[:55]}")
    if missing:
        print(f"  {len(set(missing))} reference(s) to a clause that does not exist anywhere "
              f"(pre-existing defect in the source document):")
        for number, context in sorted(set(missing)):
            print(f"    תקנה {number}  in: {context.strip()[:55]}")

    # Injected operative text otherwise keeps the blue/bold formatting of the
    # drafting note it replaced; normalize it to body text. Must run after ALL
    # tagging so it sees every injected run.
    normalized = normalize_tag_runs(document)
    print(f"formatting: normalized {normalized} injected run(s) to body text")

    # Final presentation pass over the whole body: drop the master's drafting
    # scaffolding (yellow alternative-wording highlights, red "mandatory"
    # heading colour, blue law-reference colour) and make the font uniform --
    # in particular set w:cs/w:szCs, which is what Hebrew actually renders
    # with. Also removes the source's manual chapter page breaks, which land
    # arbitrarily once optional clauses are gated out. See polish.py.
    # All manual breaks go: chapter 1 gets pageBreakBefore below instead, which
    # can't drift away from its heading the way a loose <w:br> run can.
    removed_breaks, kept_breaks = remove_page_breaks(document, keep_first=False)
    fmt = unify_text_formatting(document)
    dots = remove_punctuation_only_paragraphs(document)
    print(f"polish: removed {removed_breaks} page break(s), {dots} stray-punctuation line(s)")
    print(f"polish: cleared {fmt['highlight']} highlight(s), {fmt['color']} colour(s); "
          f"fixed {fmt['cs_font']} complex-script font(s), {fmt['size']} size value(s)")

    # Chapter headings drive both the layout and Word's own TOC field. They're
    # ordinary body-text paragraphs (no Heading style), so they're located via
    # the clause index -- chapter headings are the entries whose number has no
    # dot -- and given an outline level so the TOC field can find them.
    chapter_index = build_clause_index(document, numbering_root)
    chapters = [
        chapter_index[key]
        for key in sorted(
            (k for k in chapter_index if k.isdigit()), key=int
        )
    ]
    outlined = mark_chapter_outline_levels(chapters)
    spaced, dropped_blanks = layout_chapters(document, chapters, page_break_first=True)
    toc_ok = configure_toc_field(document)
    # The cover's title/credit are floating textboxes, which don't push content
    # down -- without this the TOC would render on top of the cover banner now
    # that the manual break inside the cover block is gone.
    page_break_before_body(document)
    enable_field_update_on_open(document)
    print(f"chapters: {outlined} heading(s) given an outline level, {spaced} spaced "
          f"({dropped_blanks} ad-hoc blank line(s) removed), page break before chapter 1")
    print(f"toc: field {'retargeted to chapter level and marked for refresh' if toc_ok else 'NOT FOUND'}")
    if not toc_ok:
        raise SystemExit("toc: no TOC field found in the document -- cannot make the TOC clickable")

    document.save(OUTPUT_DOCX)

    warning_texts = _load_warning_texts()
    comments = [
        {"id": COMMENT_ID[qid], "text": warning_texts[qid]}
        for qid in LAWYER_REVIEW_QUESTIONS
    ]
    write_comments_part(OUTPUT_DOCX, comments)

    print(f"Wrote {OUTPUT_DOCX}")


if __name__ == "__main__":
    main()
