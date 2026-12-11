# F-X285, Q3946 cold owner generation index, microscope pass 1

**Reviewed**: Working diff over `380a3237f9d43ab98aee98b9dbc16fe15be8960c`. Four files, 261 insertions and 15 deletions. All four working afterimages match the application manifest `fa19e02bc574f1252f896266d46994ba88279a453be955d1e62096bd897f3bc9`. The binding source SHA-256 is `c5f4bfa6a28efa6c2557c8ebff619d1aff49e37d77213ff559a2c2f2094b0b8c`.

**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Defects

Zero.

## Smells

Zero.

## Nitpicks

Zero.

## Not found

- **Correctness and lifetimes.** The exact-size iterator owns the previous location traversal and its offset and borrows only the existing state slice until synchronous exhaustion. It moves the same address fields, clones the same primary and auxiliary scopes and makes the same work-accounting call per record. The general collector still reserves the complete owner capacity and consumes every record. Its product callers remain the two body splice paths, paragraph XML revision, general word-revision preparation and checked table publication. The first activation is the only immediate consumer that indexes a local record during collection. See `crates/rdocx-py/src/document.rs:7176`, `:7231`, `:8565`, `:8574`, `:11382`, `:11793`, `:12369` and `:12737`.
- **Contract, error order and panics.** The active short return, current document validation, scope-width traversal, Text and Document tail scopes, owner reservation and generation/route address preparation precede the same last recoverable operation, scope initialization. Initialization checks for a held epoch, checked generation arithmetic and allocation before publishing any state. With both buffers reserved, the new collection writes each primary generation at the same zero-based ordinal, in index order, before moving that exact owner into its final vector. The state slice widths and indexes are unchanged, and the final owner, index, snapshot, removal and piece assignments retain their order. Public insert still rejects its out-of-range index before activation. Removal still tries the same tail/general paths and preserves authority activation on the false fallback. See `.claude/plans/F-X285-design.md:286`, `crates/rdocx-py/src/document.rs:4688`, `:8588`, `:12703`, `:17956`, `:18076` and `crates/oxml-py-support/src/lib.rs:370`.
- **OOXML, structure and scope.** No change to output construction, event order, namespace decisions, exported binding signatures or stubs. The shared iterator replaces the prior append helper and serves both actual consumers, without a new owner representation or stored intermediate. HLD10 describes the established publish order and HLD12 distinguishes real writes and removed rereads. HLD14 records the five actual evidence findings without changing the F285 charter or accepting a performance result. See `crates/rdocx-py/src/document.rs:8574`, `:12737`, `docs/hld/10-bindings-spec.md:5966`, `docs/hld/12-testing-strategy.md:6152` and `docs/hld/14-development-backlog.md:17579`.

## Actual evidence

- The exact private old and fixed ordinary Rust sources bind through COMPOSITION4 SHA-256 `1199f017efd8aa7c865f11bd5f2b473f2727fa751503dd10c756e62451e83d76`. Both roles passed the two new controls and the existing factory ingress and non-tail preparation-refusal controls. Empty, single and mixed bodies independently derive complete ordered scopes and the primary-generation map, with all six owner kinds, a related header and a nested table cell. The controls compare projections and complete unchanged native bytes, inspect the direct splice candidate, and verify actual next-generation birth, the returned Paragraph and reopened text. In the separate early-exit control, the held current epoch produces the expected first error and no partial state, then retries with the same generation state as explicit activation. Cold and already active false removal retain the same authority and bytes. See `crates/rdocx-py/src/document.rs:20443`, `:22168`, `:22251`, `:22318`, `:22338`, `:22374` and `:22403`.
- The independently reviewed historical before and fixed diagnostic runs each covered eight Issue407 trial-zero seats. Four cold rows kept the same positive 703 or 7,003 real generation writes and reduced finished-owner rereads from the same positive count to zero. Four warm rows in each role kept zero for both counters. Both independent role reports establish the original operations, prior warm calls, semantic outcomes, saved and reopened archives and complete maps. The affected Q3960 review checks the held-file uniqueness guard. The separately completed paired decision authenticates all 32 physical first-activation and target map readbacks and records four old RED, four fixed GREEN and four unchanged warm controls in each role. Exact paired result SHA-256 `2d78dd51a92de3e4392ab1826e6da019706a2310e0583817fdd80bdbfb61d8a9`. See `.claude/reviews/S96.1-Q3946-F285-cold-generation-old-count-prep3-actual-independent-pass1-20261207.md.tmp:13`, `.claude/reviews/S96.1-Q3946-F285-cold-generation-fixed-count-prep3-actual-independent-pass1-20261207.md.tmp:14` and `.claude/reviews/S96.1-Q3960-F285-cold-generation-paired-prep4-affected-independent-pass1-20261207.md.tmp:9`.
- The matching private ordinary candidate has actual seven-pass installed Python evidence. Identity SHA-256 `546b91792d790fa8f1c33ef2c773a21abf3a8bcb7495be340abf104f008c7e98` and pytest log SHA-256 `69c2ec5cf43e98797ba03e476f37dee4ddffa5ab5dd434fd276547fa8a279e86`. The scoped fmt and Clippy terminal is zero and the applied diff passed Git whitespace checking. The unchanged binding tests include failed-splice atomicity and shared splice publication checks. See `crates/rdocx-py/tests/test_core.py:13177` and `:17945`.

The original uninstrumented final-source Issue407 timing, the other F285 Mac and applicable Linux numerical limits and the integrated sprint gates remain pending under the approved plan. The work counts establish the removed traversal and the preserved writes. This review performed no product execution or measurement. See `.claude/plans/F-X285-design.md:309` and `docs/hld/12-testing-strategy.md:6157`.
