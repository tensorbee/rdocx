# F-X350 implementation microscope, pass 1

Reviewed the working tree on `work/f-x350-codex` at `993c0b2ff`.
The nine changed files add 2,401 lines and remove 381. The full-index
binary diff SHA-256 is
`e52b6e67595aa866e12e63f2b74e3bf84bae3ec818b911371b861a24237809eb`.
The ordinary diff SHA-256 is
`0b0cb0fbb804b5af4b55f4d60b3971ebc5848ac1bac0e4d0e0be489106927c73`.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D1. A retained foreign property can receive bare Field copy credit

`crates/rdocx-oxml/src/text.rs:20659` certifies the entire first
Word run-properties element in a simple Field result when its run has
parsed properties. The actual property reader can preserve an
unrecognized child as raw XML at
`crates/rdocx-oxml/src/run_properties.rs:1833`. A cached run with
`<w:rPr><u:packed xmlns:u="urn:x">...</u:packed></w:rPr>` therefore
receives an exclusive span through the foreign payload. The complex
result path at `crates/rdocx-oxml/src/text.rs:23712` likewise uses
the complete adjacent property span. It tests the presence of parsed
properties and the physical run boundaries.

The ordinary copy must charge an opaque gap to ordinary work. The
complete-image requirement is in `.claude/plans/F-X350-design.md:125`
and the underlying opaque-gap rule in
`.claude/plans/F-X353-design.md:7711`. Preserve the historically
qualified fresh related and legacy Form paths when restricting the
new Main and local related bare proof. The related branch at
`crates/rdocx-oxml/src/text.rs:23560` applies to local-only field
names too.

The paired public probe on this diff rendered and retained all 1, 3
and 16 copies for both forms, with either a modeled italic property
or a foreign property carrying 160 bytes. Its receipt is
`/private/tmp/s962-f350-current-trace.QiKyyHdS/cache-property-discriminator.log`.
Those output counts establish reachability. A copy at the ordinary
work boundary distinguishes the two charges.

## Smells and nitpicks

Zero smells and zero nitpicks.

## Other aspects and evidence

The public regression cases exercise the four field names, both Field
forms, Main and related owners, scalar-free ranges, callback locations,
saved XML, reopened caches and coexistence with legacy Forms. The
registration and ledger checks include a retired read, another physical
original with identical bytes, complete and clipped occurrences of one
key, an optional Form decline and fresh versus local metadata failures.
The linked receipts report 12 public regression cases, 11 lower cases
and nine Native unit cases passing. These results do not close D1.
The complete mutation qualification and corrected source remain pending.

The correctness, contract, OOXML and test lenses identified D1. The
panic and structure lenses produced no further findings. The worker
changed existing source, tests and the two declared HLD files. It added
no files under tests and left no untracked files or samples in its
worktree. The new tests use in-memory packages. The hygiene check
verified removal of all 13 superseded diagnostic executables listed in
`retired-diagnostic-executables.json`, totaling 3,215,195,952 bytes.
Active qualification inputs, executable pins and compact historical
receipts remain part of the ongoing sprint evidence.
