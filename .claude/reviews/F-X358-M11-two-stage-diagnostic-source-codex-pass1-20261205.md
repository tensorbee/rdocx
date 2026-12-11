# F-X358 M11 two-stage diagnostic, codex pass 1

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

Independent assessment of the different-author unapplied packet `.claude/scratch/F-X358-M11-REVISION-CALLBACK-TWO-STAGE-DIAGNOSTIC-UNAPPLIED1-20261205`. Read HANDOVER first, then the complete affected callback/control, full forward/inverse, preservation and frozen input pins. All seven manifest members authenticated. No moving worker or held tree was read.

Candidate Document1851932/836d74ab11d236825b8a8dc4fffcd52841eef02f2d038c679295b24de5392045 differs from normal1851461/22c2119d487a2c185e244b98ad04fecc228eb1511d880e1d5254b7fe6d2851a8 only by the two fixed print blocks. Removing those exact blocks independently recovers the complete normal byte image, including every input and assertion outside the insertions.

At `DIAGNOSTIC.document.rs:22470`, the exact existing M11 libtest-thread gate emits NORMALIZE_ENTER after the original child mutation and before the selected original normalizer branch. At `:22473`, the original Some(work) versus None branch, both original calls and both question-mark operators remain byte-exact. Only one of those original calls runs, exactly once. At `:22478`, NORMALIZE_OK is emitted only after the selected call returns Ok. An Err exits the callback through the same question-mark and cannot reach that label or Ok(true). The later outer edit unwrap and all revision/held-result/Math/Field identity and ingress assertions remain unchanged.

The enclosing tests module starts at normal `NORMAL.document.rs:18804` under cfg(test). No production body, model, source, output or public API changes. The added work is limited to thread-name gating and two fixed stderr labels. There is no extra getter, parser, scan, lock, predicate reevaluation or user/model/XML/path/index/address/scalar disclosure. Original mutable loans and return lifetimes remain intact.

ENTER without OK can locate a reached callback-normalization error, not a specific validator leaf. OK followed by the outer failure places the reached failure later in the existing revision operation. The labels do not identify opaque/scoped loop arms, prove unreached arms, import Q2489 observations or establish a product remedy. The unchanged normal Textc1f1 prerequisite and exact normal Document restoration are explicit. Root must separately authorize application after actual FULL51 wait/postauth and normal restoration, then assess its finite runtime method.

No application or runtime outcome is claimed. Only this new review file was written. No source, progress, HLD, state, target or runtime changes occurred. Review phase ENDED.
