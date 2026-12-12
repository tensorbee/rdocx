# F-X362 working diff, all aspects, pass 7

Reviewed ten product and HLD files against 39c634d16, with 3448 insertions
and 666 deletions. The diff digest is
119d176f53425f822019980e5c2d098db1023cbc5ecfe62f1b02c6c0e3c7c1e4.

**Verdict** 1 defect, 0 smells, 0 nitpicks.

## D7. Growing note inventory exercises a route absent from public rendering

The two production note identity calls explicitly pass true at
`crates/rdocx/src/template.rs:3683` and `crates/rdocx/src/template.rs:3749`.
A false argument selects the other role only in tests. With true, the gate
at `crates/rdocx/src/document.rs:62928` always takes the writer when joint
reader continuity is absent. The model-shape gate at
`crates/rdocx/src/document.rs:40507` grants joint continuity only for a
single qualifying field paragraph. The growing public-style paragraph and
footnote input cannot meet that condition. Its work assertion calls the
private helper with false at `crates/rdocx/src/template.rs:11692`.
Consequently the test can pass while real growing note inventories always
serialize the whole main part. The planned note reuse and growth witnesses
at `.claude/plans/F-X362-design.md:48` and
`.claude/plans/F-X362-design.md:2152` require the actual consumer.

Exercise the real consumer with its actual role and counters. Preserve
normalization when structural replay needs its effects, the original three
F365 errors and callback order, and the 202-byte no-write case. Demonstrate
the qualified growing positive at a real reachable note inventory boundary.

## Remaining aspects

The previous correction restores the default-namespace and imported
synthetic empty-cell cases. The 29-case F362/F365 run passed. The earlier
lower ownership and OOXML review remains applicable. No additional panic,
structure or hygiene finding. The only untracked worker files are review
reports. External qualification artifacts remain in active use.
