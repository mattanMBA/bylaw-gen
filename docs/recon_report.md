# Recon Report — Modular Bylaws Template

Source file: `מישל אוחיון - התקנון המודולרי - יוני 2026.docx` (private-company Articles of Association per Israeli Companies Law, not an amuta/public-benefit company — stated explicitly in the doc's own opening note). Written by adv. Michel Ohayon, updated per the Companies Law as of June 2026. 681 paragraphs in `word/document.xml`. No Word comments.xml, no tracked changes — all drafting instructions are embedded as plain-text conventions.

**Legend used by the document itself:**
- Red/maroon headings (hex `800e37`/`aa1248`) = legally mandatory chapters (verified: only chapters 2, 3, 4, 5 carry this color).
- Bracketed text `[...]` = either a Companies-Law section reference or a drafting/customization instruction.
- Yellow highlighter = marks a clause where more than one wording was offered (pick one).
- Explicit warning in the doc itself: internal cross-references between sections are **not** hyperlinks — any renumbering requires manually finding and fixing every reference across the document.

## XML-level facts confirmed by direct inspection

- Zero REF/PAGEREF fields; only 2 bookmarks (one is Word's built-in Cover Page block, unrelated to content).
- Only 2 of 679 paragraphs use a real Heading1/2/3 style — one of them is literally the Table-of-Contents heading itself, whose own bracketed instruction says "at the end of editing, check the numbering and page numbers."
- Chapter/section numbers (e.g. "4.הון המניות הרשום...") are literal typed characters sharing a run with the heading title — not an auto-number field, not tied to heading styles.
- `numbering.xml` has 33 list definitions / 133 `w:numPr` usages, but these back ordinary lettered sub-clause lists (a)/(b)/(c), not the chapter/section numbering scheme. No reusable numbering skeleton exists.
- Red/maroon coloring is direct run-level character formatting, not a paragraph style.
- Yellow highlight appears 35 times, consistent with "pick one of these wordings."
- Only 1 `w:sdt` (content control) in the whole file — Word's built-in Cover-Page placeholder. Real content controls are not used anywhere in the substantive legal text.
- 1 table (4 rows) — the founders' signature table. 3 footnote references in the body / 5 entries in footnotes.xml — the 3 footnote instructions on the proxy-voting form.
- "לעיל/להלן" (above/below) cross-reference phrasing appears ~106 times; explicit "בסעיף X" phrasing ~20 times, mostly citing the Companies Law itself (external, never renumbered by us). A smaller set (dozens) are genuine internal decimal cross-references (e.g. "סעיפים 9.1-9.3") that would break under renumbering — this is why the plan fixes numbering permanently rather than renumbering.

## Document structure (chapter order)

| # | Title | Mandatory (red heading) | Paragraph range |
|---|---|---|---|
| — | Cover page + usage notes + TOC | | 1–86 |
| 1 | Interpretation (definitions) | | 87–99 |
| 2 | Company name [§18] | yes | 100–103 |
| 3 | Company purposes [§7,32] | yes | 104–115 |
| 4 | Registered share capital [§33,18,34] | yes | 116–132 |
| 5 | Shareholder liability [§35] | yes | 133–138 |
| 6 | Capital changes & rights changes | | 139–169 |
| 7 | Call/forfeiture of shares [§181] | | 170–188 |
| 8 | Share pledges | | 189–194 |
| 9 | Transfer restriction / no public offer | | 195–215 |
| 10 | Share certificates & instruments | | 216–223 |
| 11 | Transfer & delivery of shares [§293,294] | | 224–250 |
| 12 | Shareholder rights | | 251–266 |
| 13 | Shareholder obligations | | 267–275 |
| 14 | Company organs & powers | | 276–295 |
| 15 | General meeting powers | | 296–310 |
| 16 | Annual meeting | | 311–326 |
| 17 | Special meeting | | 327–334 |
| 18 | Meeting notice & content | | 335–339 |
| 19 | Quorum | | 340–350 |
| 20 | General meeting chairperson | | 351–355 |
| 21 | Voting at general meeting | | 356–374 |
| 22 | Written voting & position notices | | 375–381 |
| 23 | Decision-making at general meeting | | 382–388 |
| 24 | Board of directors | | 389–433 |
| 25 | Director compensation | | 434–438 |
| 26 | Board powers & duties | | 439–453 |
| 27 | Signatory rights | | 454–456 |
| 28 | Board chairperson | | 457–461 |
| 29 | Convening board meetings | | 462–478 |
| 30 | Board meeting conduct | | 479–490 |
| 31 | Board voting & minutes | | 491–501 |
| 32 | Board committees | | 502–522 |
| 33 | CEO | | 523–533 |
| 34 | Exemption, insurance & indemnification | | 534–565 |
| 35 | Auditor | | 566–574 |
| 36 | Dividends | | 575–586 |
| 37 | Bonus shares | | 587–591 |
| 38 | Merger; buy-out of dissenters | | 592–597 |
| 39 | Donations | | 598–601 |
| 40 | Minutes | | 602–613 |
| 41 | Shareholder register | | 614–627 |
| 42 | Notices | | 628–643 |
| 43 | Amending the articles | | 644–647 |
| 44 | Founding shareholders' signatures | | 648–681 |

Chapters with **no** customization points found: 1, 10, 25, 27, 37 (and 44 only has form blanks, no decisions).

## Full inventory of decision points (1–116)

### Cover page / opening notes
1. Company name blank: `"התקנון של ________ בע"מ"`; date-of-version blank. Affects: recurs throughout (transfer deed ch.11, proxy form ch.21, signature page ch.44).
2. TOC heading meta-note: "[at end of editing, check numbering and page numbers]" — not a question.

### Ch. 2 — Company name [mandatory]
3. Company name (Hebrew) — blank, central, referenced everywhere.
4. Optional additional official-language name (English/Arabic) — optional clause.

### Ch. 3 — Company purposes [mandatory]
5. Choice of 3 alternatives: (1) any lawful business unrestricted (default/implied), (2) any lawful business except listed excluded types (+ blank to list them, delete §3.1), (3) specific stated business only (+ blank to specify).

### Ch. 4 — Registered share capital [mandatory] — **GLOBAL SETTING chapter**
6. Capital amount + share count + par value — multiple blanks (digits + words). Huge downstream impact: share-transfer deed (ch.11), notices (ch.42), all voting/dividend/liquidation discussion.
7. Additional share class (preferred etc.) as an option — blanks for class name + attached rights.
8. **Par-value vs. no-par-value shares** — structural alternative. Affects ch. 5, 11, 36 wording.
9. Explanatory note on legal effect of "no par value" choice — note only.
10. Wording variant tied to the no-par-value choice.
11. Optional clause: special rights detail when there are multiple share classes.

### Ch. 5 — Shareholder liability [mandatory]
12. Wording depends on ch.4 par-value choice (par-value wording).
13. Wording depends on ch.4 par-value choice (no-par-value wording).
14. Critical drafting warning: must not state "company's liability is limited" — warning only, no blank, not a question.

### Ch. 6 — Capital & rights changes — **recurring global default candidate**
15. Majority % required for capital changes — blank, affects rest of chapter (capital increase/cancellation, share consolidation/split, capital reduction).
16. Missing reference to where veto rights are defined + note to coordinate with shareholders' agreement if any.
17. Majority required for class-meeting decision — blank.
18. Pre-emption right (ROFR on new share issuance) block — 3 alternative full wordings for §6.9: (a) default right granted, (b) example clause with no such right, (c) right waived unless a majority (blank %) decides otherwise.

### Ch. 7 — Call & forfeiture of shares
19. Entire chapter is optional (permissive mechanism under §181).
20. Notice period before call — blank (default 14 days).
21. Notice period before forfeiture — blank (default 30 days).
22. Note explaining consequence (dormant shares) — note only.

### Ch. 8 — Share pledges
23. Payment grace period — blank (default 14 days).

### Ch. 9 — Transfer restriction (ROFR to third parties)
24. Entire chapter optional; omitting it triggers a legal requirement to attach the company balance sheet to the annual report — this consequence must be shown to the user if they choose to omit.
25. Optional extensions: Right of First Offer, Bring-Along, Tag-Along mechanisms.
26. Repeated warning about the balance-sheet consequence.
27–29. Three separate day-count blanks inside the ROFR mechanism itself (offer response window, exercise window, closing window).
30. Optional "lock-up period" clause (not present by default).

### Ch. 11 — Transfer & delivery of shares
31. Full share-transfer-deed form block (~10 blanks: transferor name/address, consideration amount, transferee name/address, share class incl. conditional par-value phrasing tied to ch.4 choice, share numbers, company name, date, witnesses).
32. Optional: add the ch.9 transfer restriction conditions into this clause too.
33. Notice period for transfer decision — blank (default 3 weeks).
34. Response period — blank (default 60 days).
35. Destruction-of-old-instruments period — blank (default 3 years), appears twice in same paragraph.

### Ch. 12 — Shareholder rights
36. Note: this duty is mandatory, cannot be contracted around — not a question, flag as "do not ask."
37. Optional: add further shareholder rights per §183.

### Ch. 13 — Shareholder obligations
38. Optional: add further shareholder obligations per §183.

### Ch. 14 — Company organs & powers — **GLOBAL SETTING chapter**
39. **CEO appointed yes/no** — major optional organ. Massive downstream impact: referenced conditionally in ch. 24, 26, 28, 33 (every "[if a CEO was appointed]" clause).
40. Optional: define additional organs (chairman, CFO, secretary, treasurer, legal counsel, etc.).
41. Optional: veto rights for certain decisions (linked to ch.6 item 16/17).
42. Choice of which organ holds residual authority.
43. Note: clause 14.4 (delegation of authority between organs) is optional/permissive.
44. Residual-authority-clawback clause: 3 blanks (organ / matter / duration) + warning notes about consequences of clawing back authority.
45. Mirror clause for board clawing back authority from CEO "[if appointed]" — depends on item 39.

### Ch. 15 — General meeting powers
46. Auditor terms set by board only if ch.35's 34.3-style clause was included — cross-reference dependency.
47. Note tied to merger-restriction choice if set elsewhere.
48. Optional: if share-capital-committee power to appoint directors is instead given to another organ (e.g. board itself), this power must be omitted — depends on ch.24 appointment-mechanism choice.
49. Optional: add further topics reserved for general-meeting decision.

### Ch. 16 — Annual meeting
50. Optional mechanism: company may waive the annual-meeting requirement entirely (financial statements sent to shareholders instead) — full alternate wording block.
51. Conditional reference to note in §15.7.
52. Optional: allow appointing auditor for up to 3 consecutive years (linked to ch.35).
53. Optional: additional topics for annual meeting discussion.

### Ch. 17 — Special meeting
54. Note: adopting written-voting mechanism (ch.22) may require different wording for §17.3 — cross-reference dependency.

### Ch. 18 — Meeting notice & content
55. Optional: §68 allows different notice rules than the default §18.1 wording.

### Ch. 19 — Quorum — **recurring numeric defaults, not bracket-marked**
56. Default numbers embedded in prose (2 shareholders / 25% voting rights / half-hour grace) — changeable per note in item 57.
57. Framework statement: §81 allows overriding all quorum rules (numbers, dates) — treat as "all quorum parameters are configurable."
58. Notice-of-adjourned-meeting deadline — blank (default 21 days).
59. Note: chapters 19–20 don't apply to a single-shareholder company — applicability note, not a question itself.

### Ch. 20 — General meeting chairperson
60. Wording depends on whether a board chairperson exists (ch.28 choice).
61. Note: §81 allows several structural alternatives (no chairperson needed, or board chair doubles as meeting chair, etc.) — structural choice.

### Ch. 21 — Voting at general meeting
62. Optional: prohibit voting by proxy (default: proxy allowed).
63. Proxy-deposit deadline before the meeting — blank.
64. Full proxy-voting form block: appointer name/ID, company name, up to 3 alternative proxy names/IDs, share count (footnote: "must state share count"), share class (footnote: "must state share class"), meeting type — general/class (footnote: "mark meeting type, delete the inapplicable one"), meeting date, signature date.
65. Optional: exclude remote-communication meetings (default: allowed per §77 unless excluded).

### Ch. 22 — Written voting & position notices
66. Entire mechanism optional; may be adopted fully, partially, or not at all — topics list and timelines are customizable. Cross-references ch.17 item 54 and ch.21 item 62.

### Ch. 23 — Decision-making at general meeting — **recurring global default**
67. Alternative voting method (show of hands, special decisive rights, etc.) instead of headcount/share-weighted default.
68. **"Ordinary majority" is the document's blanket default voting threshold** — §85 allows setting a different decision rule globally or per-topic. This affects most general-meeting decisions throughout the document — treat as the second recurring global default (alongside item 15).

### Ch. 24 — Board of directors — **GLOBAL SETTING chapter (appointment mechanism)**
69. Who sets the number of directors (general meeting default vs. e.g. the board itself) — structural choice.
70. Maximum director count — blank (minimum fixed at 1 by law).
71. **Director appointment mechanism** — major structural choice: appointment at annual meeting (default) vs. other mechanisms, or a combination — cross-references ch.15 item 48 and ch.16 item 51.
72. Note: a clause (deferred/future appointment) is optional, not mandatory.
73. Corporate entity eligible to serve as director — default yes, reversible in the articles.
74. Note on alternative director-dismissal mechanisms (who appoints, dismisses; extending dismissal rights to directors board didn't appoint).
75. Absence-based termination: 2 blanks (consecutive meetings missed / meetings missed within a year) + note this ground is optional, additional to the mandatory grounds.
76. Alternative mechanism for filling board vacancies (e.g. board may convene a special meeting to appoint more directors).
77. Note: alternate directors, alternate-serving-as-alternate, and disqualified persons as alternates are all disallowed unless expressly permitted — clarifies this whole clause (24.17) is a permissive add-on.

### Ch. 26 — Board powers & duties
78. Option: short generic powers clause ("board has all powers per the Companies Law") vs. detailed enumeration.
79. Optional: add further topics; board may be granted CEO's powers if no CEO appointed — depends on item 39.
80. CEO appointment/dismissal by board "[unless company decided not to appoint a CEO, or granted this power elsewhere]" — depends on item 39.
81. Note: 3 statutory ways to approve a "distribution"; company may adopt either of the other two — cross-references ch.36.

### Ch. 28 — Board chairperson
82. Entire role optional (private company not required to have one).
83. Alternative selection process (e.g. general meeting chooses instead of the board), term limits, timing of selection, etc. — structural choice.

### Ch. 29 — Convening board meetings
84. Number of directors required to convene a meeting depends on board size (e.g. 1 director sufficient if board ≤5) — structural/numeric, tied to item 70.
85. Deadline if no meeting convened within period — blank (default 14 days).
86. Advance-notice period — blank (alternative e.g. 48 hours).
87. Optional: different rules for what level of detail the notice must contain.
88. Optional: ability to convene without advance notice if all directors consent — default allowed, can be excluded.

### Ch. 30 — Board meeting conduct
89. Remote-communication board meetings — default allowed unless explicitly excluded.
90. Written resolutions without a meeting — default allowed unless excluded.
91. Optional: different minutes-recording rules.
92. Alternative quorum for board meetings (e.g. mandatory presence of specific directors).

### Ch. 31 — Board voting & minutes
93. Alternative voting method (e.g. director's vote weighted by the shareholding of whoever appointed them).
94. **Chairperson's casting/tie-breaking vote** — default per law is chair gets an extra vote on a tie; must include an excluding clause if this is NOT wanted — binary, significant.
95. Optional: rules for minutes wording.

### Ch. 32 — Board committees
96. Optional: audit committee may include non-board members unless prohibited.
97. Optional: committee decisions/actions may be restricted to recommendations only (not binding decisions).
98. Note: a topic only applies if the board was granted power to appoint directors — depends on item 71.
99. Note: the listed non-delegable topics are fixed by law, but company may add further non-delegable topics.

### Ch. 33 — CEO
100. Alternative CEO-appointment mechanism — depends on item 39.
101. Optional: include additional officer roles (e.g. chief business officer) and their power split/appointment/dismissal.

### Ch. 34 — Exemption, insurance & indemnification
102. Exemption-from-liability clause — entirely optional; if included, may be limited to specific officers and specific conditions; requires **free-text legal drafting** in 3 blank paragraphs, not just a number/date.
103. Indemnification — choice between 2 mechanisms (advance/retroactive) or both, with 3 sub-options under "advance" + a note that an indemnification letter must be issued matching whatever was chosen.

### Ch. 35 — Auditor
104. Optional: limit appointment to up to 3 consecutive years (linked to item 52).
105. Who sets the auditor's fee — general meeting vs. board (linked to item 46).

### Ch. 36 — Dividends
106. **Dividend-approval mechanism** — choice among 4 alternatives: (a) board, (b) general meeting (bound by board recommendation, can only decrease), (c) board after meeting sets a cap, (d) any other method the board approves as not prohibited. Cross-references item 81.
107. Unclaimed-dividend forfeiture period — blank + note that the company may also commit never to distribute dividends / restrict further.

### Ch. 38 — Merger; buy-out of dissenters
108. Optional: company may commit in its articles to avoid mergers, or condition them, per §324.
109. **Squeeze-out threshold** — default 80%, changeable numeric parameter (not bracket-marked but explicitly notable).

### Ch. 39 — Donations
110. Annual donation cap amount — blank, with alternative generic wording ("reasonable amount") option.
111. Optional: delegate this authority to another organ, or split authority for approval vs. amount-setting.

### Ch. 40 — Minutes
112. Optional: more detailed alternative minutes mechanism (recording, stenography, video, etc.).
113. Note: special companies (banks, government companies, insurers) are subject to additional rules — applicability note, not itself a choice.

### Ch. 41 — Shareholder register
114. Optional: add further mandatory-registration fields beyond the statutory minimum.

### Ch. 42 — Notices
115. **Notice-channel multi-select** — choose one or more of 4 channels: mail/personal delivery, publication in two daily papers, fax, email (subject to prior written shareholder consent).
116. Notice-timing blanks within the mail channel — 72 hours domestic / 10 days abroad, both changeable.
(Non-bracketed constant: 60-day response deadline elsewhere in this chapter — not flagged as a blank but same numeric-default category as item 56.)

### Ch. 43 — Amending the articles
117. Optional: require a different (higher) majority to amend the articles overall or specific clauses; note that if capital is divided into classes, no amendment harming a class's rights may be made without that class's approval — cross-references items 15/68 and item 17.
118. Optional: subject articles amendment to an external agreement (§22).

### Ch. 44 — Founders' signatures
119. Signature table: name/address/ID/share class/share count/signature per founder — dynamic-row form.
120. Date/place/witness blanks on the closing signature block.

## Post-recon additions (not in the original source document)

Items below were added to the schema after this recon by explicit request; unlike items 1-120, they have no corresponding bracket/wording in the source docx, so fresh clause text was authored for them (see `template/build_template.py`'s module docstring). Kept out of the numbered list above so existing "item N" cross-references stay valid.

- **Ch. 33 — CEO**: who appoints/dismisses the company's officers other than the CEO (`officer_appointment_mechanism`) — choice between the board or the CEO. Depends on item 39 (`ceo_appointed`), same as item 100. Distinct from item 101 (which is about *defining* additional officer roles, not who has the power to appoint/dismiss them).

## Category totals

| Category | Description | Approx. count |
|---|---|---|
| (a) Explicit alternatives in text | "Option 1/2", yellow-highlighted alternate wordings, choice among mechanisms | ~30 |
| (b) Blank to fill in | Numbers, percentages, days, names, addresses, forms (transfer deed, proxy, signature table) | ~45 |
| (c) Optional whole clause/chapter | Can be included or omitted entirely (ch. 9, CEO, board chair, alternate directors, audit committees, written-voting) | ~30 |
| (d) Note/instruction only | No adjacent blank — drafting warnings, legal background, applicability reminders | ~15 (overlaps a/c) |
| (e) Other | Numeric parameters "baked into" ordinary prose without brackets, but changeable (quorum 25%/2 shareholders, 80% squeeze-out) | ~5-6 |

## The two highest-impact "global settings"

1. **Share capital structure** — par-value vs. no-par-value (ch. 4) — affects wording in ch. 5, 11, 36.
2. **CEO appointed** — yes/no (ch. 14) — affects wording in ch. 24, 26, 28, 33 (every "[if appointed]" occurrence).

Additional recurring global defaults worth handling once, not per-occurrence:
- "Ordinary majority" (ch. 23.2) — the default voting threshold referenced implicitly throughout.
- Capital-changes majority % (ch. 6 opening).

## Meta-instructions in the document (drafter-facing only — never goes in the final docx)

Main block (paragraph ~6/17, appears twice, likely due to placement in a text box / separate cover page):

> "Notes for attention and correct use:
> The articles are adapted to the Companies Law as worded in June 2026. Changes in the law may require changes to the articles.
> These articles are intended for a private company only; not adapted for a private company that issued bonds, or a public-benefit company.
> Provisions that must be included by law are marked with red headings.
> References to the relevant Companies Law sections appear in square brackets [in blue].
> All text in [square brackets] includes references and instructions for adapting the articles.
> Where more than one wording was offered for a provision, the different wordings are marked in yellow highlighter.
> In-text references to other sections of the articles are not Word 'linked references.' Therefore, references must be manually updated following the addition or removal of a main section or sub-section, as applicable."

Other targeted meta-notes:
- Paragraph 25: TOC heading note about checking numbering/page numbers at the end.
- Footnotes 1–3 on the proxy form (ch.21, paragraph ~367): "state the number of shares," "state the share class," "mark the meeting type and delete the inapplicable one."
