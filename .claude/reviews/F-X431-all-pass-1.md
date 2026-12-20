# F-X431, all aspects, pass 1

**Reviewed**: working tree based on `c1c299eaf`, reconciled to the approved
plan at `b825657df`. Two files, 120 additions and eight removals.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Acceptance evidence

- A1. Checked nominal and eligible denominators against the documented
  publisher reconciliation and independently counted each disposition in
  the checksummed 1,000-row case-keyed stage receipt. Mac redlines have
  1,000 eligible pairs. Windows has 998, with two absent Word references.
  Generation failures, scored PDFs and written redlines without a comparable
  PDF account for the remaining slots. The record preserves missing eligible
  candidates as zero and keeps unknown Word open or export causes unassigned.
  See `.claude/plans/F-X431-design.md:46`, `:133`, `:146` and
  `docs/hld/12-testing-strategy.md:6982`.
- A2. Independently joined both 1,000-row conversion receipts by unique
  manifest stem. The per-case font and PDF measures agree across release
  and candidate. Bundled produced 1,000 readable PDFs and 94 clean page-count
  mismatches per view. System produced 999 and 97, with the same multilingual
  positioning failure. Joined all 1,000 local redline keys to the published
  keys. Release reproduces the publisher's exact 200 strict and 956 best-effort
  written sets. The candidate adds five strict pairs without dropping a
  prior written pair. Best effort retains its exact set. The documented
  holdout fixes the membership rule and digest before product work. Local
  negative controls discriminate duplicate IDs, out-of-manifest rows and
  missing output. See `.claude/plans/F-X431-design.md:22`, `:79`, `:140`
  and `:212`.
- Independently checked four native-witness hashes, read the saved
  projections' body text and revision elements, and confirmed the PDF
  contains the updated paragraph and deleted original on one page. The
  accepted and rejected copies have the expected text and no pending
  revisions. The pinned scorer control matches the publisher's individual
  score to its reported precision. See `.claude/plans/F-X431-design.md:96`
  and `:110`.
- The diff changes evidence and testing documentation only. Product code,
  CLI defaults, schema writers and deterministic output baselines are
  unchanged. Working-tree diff validation passed. Inspection found no
  remaining benchmark staging directories or transient runner script.
  The canonical receipt directory holds compact provenance, transport
  records and the small native witnesses.

## Final qualification pending

Full native platform qualification, including Windows Word availability,
the complete Mac and Windows visual score matrices, and the native opened,
scored, Accept All and Reject All outcomes remain due. The publisher's
exact Mac font inventory is still needed to attribute the five clean
page mismatches between the local system-font count and the publisher's
count. The held-out and independent benchmark verification remain due at
the final integrated gate. The Mac generation counts and ordinary native
witness establish the scoped provider observations.
