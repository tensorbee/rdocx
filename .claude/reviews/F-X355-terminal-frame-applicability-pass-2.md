# F355 terminal-frame applicability, pass 2

Defects: 0. Smells: 0. Nitpicks: 0.

Disposition: Q407's corrected error timing is source-supported. The terminal None arm has no applicable cause within the stated successful current frame-producer chain. This is a bounded source-domain conclusion, not global Rust unreachability, a zero-event runtime result, branch coverage or permission to delete defensive code. No source, work, funding, test-waiver, B1/B2 or formal/final acceptance follows.

## Authentication and independence

Confirmed the fresh report absent and git-untracked. Read the sole F355 Q405/Q407 amendments, current progress, complete HANDOVER, original facts, FACTS-V2, FACTS-V3, both correction notes and pass1. The reviewer authored neither Root's applicability note nor this correction. Earlier F355 source-preparation and Q400 runtime-review work does not supply independence for reapproving those artifacts here. This pass assesses the separately authored terminal argument and its current factual citations.

Authenticated every member against all three manifests: original94d9be497fce6eb15d0d36d392e3900fc5fb879a19dcc88eae8166415d15bd77, citation supplement1c8b93aed298cbc81f109b678cbb7b5a92a4a2ece779bb8668f7c0663e3fe8c4 and error-timing supplementbe6a0b67b11dc26a0944aa1387c16c6e1ae5b3c430754d0a475efcfe6538dfee. All five PINS file hashes/lengths match, including canonical Native6ba15d67, lower3863ab1f and actual private Candidate232f281f. Evidence: `.claude/scratch/F-X355-terminal-frame-applicability-20261121/MANIFEST.json:1`, SUPPLEMENT-MANIFEST.json:1, ERROR-TIMING-MANIFEST.json:1 and PINS.json:1.

A direct full-text comparison confirms FACTS-V3 changes only the overbroad final Source-error sentence in FACTS-V2's paragraph17. It now distinguishes model/root/body-frame writer failure from subsequent scoped assembly failure. Original facts, supplements and pass1 remain preserved. Evidence: `.claude/scratch/F-X355-terminal-frame-applicability-20261121/FACTS-V3.md:17` and ERROR-TIMING-CORRECTION.md:3.

## Actual successful producer and corrected error order

Native root_start_tag needs a first ?> pair and a later > byte, with no stronger parsed namespace or imported-root assertion. Evidence: `crates/rdocx/src/document.rs:10884`.

Lower write_part starts with a fresh Vec, calls write_part_contents with fallible propagation and splits only after successful completion at the real recorded mark. write_part_contents validates the model/root scope, emits the XML declaration and real document start, then background/body. CT_Body::write_marked validates the body, emits its start and only then marks the boundary. Frame mode skips children. Therefore the successful returned head contains the bytes needed by root_start_tag before the marked split. Neither retained child bytes nor an optional kept frame replaces that head producer. Missing marks, body/section/end writer errors or validation errors prevent successful frame return. Evidence: `crates/rdocx-oxml/src/document.rs:14542`, :14554, :14563, :14590, :14592, :14597, :14099, :14101, :14102 and :14618.

The revised timing is exact: assemble_in first obtains its successful frame at Native11846, then scoped compose_sources, declaration, repeat_source and finish_source may fail at11861-11864. Those later errors propagate Err through the original question marks. They neither retroactively make frame production fail nor return serializer None. Ordinary root-declaration and later context-piece copy errors likewise propagate Err. Evidence: `crates/rdocx/src/document.rs:11846`, :11861, :11879 and :11911. Q407 resolves pass1 N1 without altering either None condition or error/work policy.

## None, real retry and retained limits

The full assemble_in body contains exactly two None returns: failed root_start_tag at Native11848 and nonempty mismatching kept_root at11891. The first is unavailable after the successful producer established above. The second requires a supplied kept_root, passed only through reused.then_some at11777. Evidence: `crates/rdocx/src/document.rs:11848`, :11890 and :11777.

Actual reuse is set only after a retained block qualifies at Native11706-11707. A None with reuse takes the guarded recursion with kept=None at11797. That call has empty kept blocks and no kept-root argument, so it cannot acquire reuse from those old blocks or reach the root-mismatch None. Its successful frame retains the same lexical Some invariant. A failed producer or assembly instead propagates its actual Err. The terminal None arm at11798 consequently lacks an applicable None producer within this current caller chain. Evidence: `crates/rdocx/src/document.rs:11648`, :11651, :11681, :11706, :11707, :11797 and :11798.

FACTS-V3 retains the distinction between this arm and the genuine changed-root retry, alternate read/vector/proof fallbacks or arbitrary direct helper input. Existing A1 observations remain attributed finite retry evidence, with one serialized child and their own Before/Candidate results. They do not count terminal events. Q400 lifetime/baseline results remain separate. Evidence: `.claude/scratch/F-X355-terminal-frame-applicability-20261121/FACTS-V3.md:19`, :23, :25 and :27, `.claude/reviews/F-X355-staged-arc-frontier-runtime-pass-1.md:17` and `.claude/reviews/F-X355-q400-nested-runtime-pass-1.md:5`.

The defensive arm remains present. No fake head, injected hook, changed root_start_tag, artificial positive, branch deletion or waiver is proposed. Existing real refusal/atomicity and retry-demand controls, original25 source/artifact limits, ordinary/scoped work, Source/Field funding, allocation/frame/cache bounds and full B1/B2/formal/final obligations remain unchanged. A future alternate head producer or None condition needs fresh assessment.

Only this fresh report was written. No source edit, compiler, test execution, process probe or network action occurred. Review ends here.
