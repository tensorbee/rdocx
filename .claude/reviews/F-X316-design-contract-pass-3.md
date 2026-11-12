# F-X316 design contract review, pass 3

Independent review of revision 3 of `F-X316-design.md` (sha256 4c257597) against `.claude/commands/design.md` "Design validation before approval" and "Contract closure pass". Revision 2 (`F-X316-design.rev2.md`, 68d095fd) was used for diffing. The reviewer is not the author and ran no builds. Evidence read: the revision diff, `logs/f316e-{base,proto}-run2.log` and `-run3.log`, `probes/probe_f316e.rs`, the `add_chart` writer source, and source at canonical HEAD bc369bff.

## Verdict

Closed. Zero Defects, zero Smells, one Nitpick. Every pass 2 finding is closed, and the drafter's dispute of pass 2 S1 is correct. The plan can go to INT approval.

## Revision diff and pins

- `diff -u` of revision 2 against revision 3 gives 6 hunks, 17 insertions and 6 deletions, as reported. The changes are:
  - the revision 3 header and finding table (`F-X316-design.md:30-40`)
  - the Error order exhaustion bullet (`:183`)
  - the F-X314 splice citation (`:247`)
  - A7 (f) and A8 (d) (`:266-267`)
  - the HLD 10 exhaustion sentence (`:313`)
  - the Q-S961-INT-28 row (`:347`)

  No A-ID outcome, pin or approach text changed.
- Canonical HEAD is now bc369bff. Since ce801eb3 it adds only F-X314 clarification 3 to `.claude/plans/F-X314-design.md`, which touches none of the three `field.rs` overlap sites F-X316 names. Every F-X316 pin holds.

## The S1 dispute

The drafter is right, and the premise of pass 2 S1 was partly wrong. Pass 2 assumed the authored chart part carries an XML declaration. It does not.

- `Document::add_chart` stores the bytes from `oxml_chart::authored_chart_parts` unchanged (`crates/rdocx/src/document.rs:33069-33104`, `set_part(&chart_part, chart_xml)`).
- Those bytes come from `CT_ChartSpace::to_xml` (`crates/oxml-chart/src/lib.rs:377`). It writes `c:chartSpace` as the first event on a fresh `Writer`, with no `Event::Decl` (`:12205-12215`).
- Runs 2 of both exports panic at `probe_f316e.rs:277:41` with `called Option::unwrap() on a None value` (`logs/f316e-proto-run2.log:28-29`, `logs/f316e-base-run2.log:28-29`). The panic follows the last `picture-part-name` line, so it is the `chart-target` branch's `text.find("?>")`. The saved part therefore holds no `?>` at all.
- Run 3 used `map_or(0, ..)`, so the comment sat at byte 0. The observed `chart-target n=1 sections returned` and the `n=2` `embeds renamed target` refusal (`logs/f316e-proto-run3.log`) were made on that placement.

A comment at byte 0 of a part with no declaration is well-formed, so revision 2's "starts with" was accurate for the authored part. Revision 3's wording (`:266`) is correct for either case and matches the evidence: after the declaration when there is one, otherwise at the first byte. S1 is closed.

## Pass 2 nitpicks

| Finding | Closed | Verification |
|---|---|---|
| N1 | Yes | `:347` commits the INT to recording Q-S961-INT-28 in `docs/sprints/CURRENT_SPRINT.md` in the approval commit, which is where INT-26 and INT-27 live. The approver must carry it out |
| N2 | Yes | `:247` cites HEAD `field.rs:7505` (`replacement: new.as_bytes().to_vec()`), verified, with `:7173` kept as historical |
| N3 | Yes | `:183` names the three loops unreachable in practice and inventory only. The cites `document.rs:6681-6701`, `field.rs:7229-7238` and `:6326` are verified |
| N4 | Yes | `:313` uses `rich mail merge relationship allocation failed for {owner}: relationship id range is exhausted`. This matches the format at `field.rs:6463` (`{destination_owner}: {error}`) with the exhaustion error of `document.rs:6403` and `:6412`, and the observed A7 (d) instance for the main part |
| N5 | Yes | `:267` routes A8 (d) through the `Body` field template of A3 (b), a field-only top-level paragraph that accepts a fragment |

## Findings

### Defects

None.

### Smells

None.

### Nitpicks

**N1. The new HLD 10 sentence chains two rules in one sentence.** `F-X316-design.md:313`. The appositive "where `{owner}` is the destination part that owns the relationship, the main document part for a main-body relationship" is followed by ", and a later record's fragment whose opaque payload ...". On a quick read the opaque payload rule looks like part of the `{owner}` definition. The text is accurate. Splitting it into two sentences at "relationship, and" would keep the tracked HLD easy to read.
