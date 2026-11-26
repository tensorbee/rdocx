# F-X398, microscope, pass 4

**Reviewed**: the exact adoption and composition of lint candidate `737ae8b9aa0b7e31837afdb2b730aca671bf0651e5fb20b70630cd014b8662e2` plus the sole Q1047 diagnostic wording correction, producing live worker comparison.rs `fbc4c90fc3aaef2a87927d0c6aca0401738283d4f6a3c8cb648e2e17e29e73ec` at 1861577 bytes. The whole seven-file working diff on branch `work/f-x398-codex`, HEAD and Base `b83aab4b3b83277147d55fbf47c0a7b3e4cd7f2b`, measures 8836 additions and 510 deletions across the same seven files, independently confirmed by `git diff --shortstat`. This is a bounded affected pass, not a full 8829-line replay.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Identity, independence and inputs

Reviewer is GLM A, model dgx/GLM-5.3-Flash-EXL3, host opencode. I did not author F-X398 product source, tests, the lint candidate or any adoption script. GLM B authored the source and candidate packets and executed the adoption through the supervised transport. The ended full pass 3 was written by a retired independent reviewer session and is consumed, not reauthored. I wrote only this review file. No source, plan, progress, tracker, scratch, Cargo, rustfmt, product test, network, git mutation, cleanup, process sweep or target access occurred. Held trees f286-codex, f300-codex and s954f268-grok were not touched, even read.

Canonical state confirmed by me: canonical HEAD `fac74953`. `.claude/plans/F-X398-design.md` read through Q1047 and Q1049 to Q1051. Canonical `CURRENT_SPRINT.md:138` records F-X398 in-progress, M, owner opencode. The actual legacy branch `work/f-x398-codex` with Base `b83aab4b` is retained per the ownership ruling, and `git status` shows the same seven modified files throughout.

Authenticated custody inputs, each read as text and byte-verified.

- `F-X398-lint-successor-proposal1-20261125`, manifest `5722b0bf8e0f24334879f63f82548150df0de9fae61988149bd682502ff769ec`. HANDOVER read first. All 16 members re-hashed on disk and exact, including before-comparison.rs `ad511cc06` at 1861356 bytes, fixed-comparison.rs and fixed-prerustfmt.rs both `737ae8b9` at 1861578 bytes, and SOURCE-PINS.json `6ae0ffee`.
- Root observation `F-X398-INT-post-adoption-source13-20261126.json`: actual final source13 pins with comparison.rs `fbc4c90f` at 1861577 bytes, config5 exact, no Root product source edits, Cargo tests and mutants NOT RUN.
- Root equation `F-X398-INT-Q1047-final-equation-20261126.json`: forward-only restorer edit, unique replacement byte offset 792862, inverse from the changed result equals the entire candidate, ledger diagnostic unchanged.
- Actual application record `F-X398-GLM-source-application-actual-20261126.json`: session `ses_de8cd2da9ffek3sTjoZpih2XDG`, tool call completed with exit 0, pre and post peers12 plus config5 ALL EXACT, before live `ad511cc06`, written live `fbc4c90f`.
- Adoption script `F-X398-Q1047-source-adopt3-20261126.py`, SHA-256 `263b4e4cb2c2c2af0b732b594f201ee76fc4bb152965e1983069c60844e6cc19`, read as ordinary text only, never executed by me. It checks branch and full HEAD with checked git exits, resolves packet CONFIG.json inside the sealed packet and the four external config files at the worker root, bounds the restorer by its actual following top-level function, replaces exactly one diagnostic occurrence, proves the whole result and exact inverse against candidate737 with byte operands, asserts the written bytes equal the expected final, and verifies peers12 and config5. All six Q1049 defects are addressed: full HEAD binding at lines 18-19 and 57-61, packet-relative CONFIG at line 49, next-function bound at lines 24-25 and 87, real byte equation at lines 91-98 instead of an always-true observation, no mixed bytes/text operands, and asserted written bytes at line 103.

## My own equation verification

I verified with read-only hashing and text-comparison utilities only. No product code and no adoption script were executed, and no Cargo or test ran.

- Live peers12 and the four worker configuration pins (Cargo.toml, Cargo.lock, rust-toolchain.toml, crates/rdocx/Cargo.toml) all match SOURCE-PINS.json exactly right now. The fifth config member, the packet CONFIG.json, matches its own sealed CONFIG5-INDEX and manifest record. The only source13 delta is comparison.rs itself.
- Live comparison.rs is exactly 1861577 bytes, SHA-256 `fbc4c90fc3aaef2a87927d0c6aca0401738283d4f6a3c8cb648e2e17e29e73ec`, matching the Root observation and the dispatch.
- A whole-image line comparison between live and candidate737 produces exactly one differing region: candidate line 20272 `rendered properties have no direct Word body` versus live line 20272 `published paragraph has no direct Word body`. The one-byte length difference accounts for 1861578 to 1861577. No other byte differs.
- The replacement is bounded exactly by `fn restore_whole_hyperlink_envelopes(` at comparison.rs:20223 and the following top-level `fn finalize_whole_entries(` at comparison.rs:20389. The changed line sits inside the restorer at comparison.rs:20272, in the body-scan `ok_or_else` selecting the single direct Word body child.
- The ledger helper diagnostic at comparison.rs:19565 still reads `rendered properties have no direct Word body`, unchanged, as Q1047 requires.

## Q1047 closure and N1 disposition

Ended pass 3 N1 cited comparison.rs:20270 as a nitpick: the restorer reused the ledger helper's rendered-properties diagnostic for a published-paragraph parse failure. The adopted source closes it exactly as Q1047 directs. The restorer now names its own context (`published paragraph has no direct Word body` at comparison.rs:20272), the helper message is preserved at comparison.rs:19565, and the error variant, refusal predicate, ordering and all assertions are unchanged, since the edit is one string literal inside one `ok_or_else`. Pass 3 N1 is closed on the current source. Zero nitpicks remain in this pass.

## Full pass 3 applicability and the five lint edits

The ended pass 3 audited the entire seven-file implementation on live `ad511cc06` plus the exact prospective 737 overlay, all six aspects, reaching 0 defects, 0 smells, 1 nitpick. I consume that full audit for the whole implementation composition and do not claim to have independently reread all 8829 old additions. Its applicability holds because my own verification shows the current whole source equals the exact image that pass 3 already carried as its prospective composition: candidate737 everywhere, with the sole N1 wording line now changed. The source adoption already happened, all product source is frozen at `fbc4` for this review, and the five lint edits were actually qualified by the recorded A/B/C batch on 737, not by a fresh check on `fbc4`. Pass 3 covers their whole composition, so no new qualification is due from this pass. Strict scoped checks on the adopted source remain pending and belong to INT's separate steps.

## Affected aspects on the current delta

- Correctness: no finding. The delta is one string literal. The diagnostic fires only when the published story wrapper does not yield exactly one direct Word body child, a refusal that existed before with the same control flow, per the identical surrounding lines at comparison.rs:20260 through 20274.
- Contract: no finding. Q1047 directs exactly this caller-specific wording in the restorer only, preserving the helper's separate message, variant, predicate, ordering and assertions. Nothing more changed.
- Panics: no finding. An `ok_or_else` on an already-bounded iterator chain, no new indexing, unwrap or arithmetic.
- OOXML: no finding. No serialization, namespace, child-order or unmodelled-subtree surface touched.
- Tests: no finding. No assertion or test input references either diagnostic string in the changed region, and the refusal behavior is unchanged, so recorded runtimes retain applicability to the same semantics.
- Structure: no finding. No new construct of any kind.

## Not found

No regression from the wording change exists, no second occurrence of the new or old string outside the two intended sites was created, and no semantics, condition, error variant or ordering moved. Reporting zero defects, zero smells and zero nitpicks is supported by the byte-exact equation, not assumed.

## Exclusions and pending debt

Q1049, Q1050 and Q1051 are admission, transport and provenance corrections, not semantic test results, and I record no runtime credit from them. The earlier rejected script proposals never ran and are not credited or rewritten. Prior functional regressions retain their own source epochs and verified applicability, and I claim no fresh runtime. The seven mutant recipes still refer to candidate 737 and remain unapplied, uncompiled, unrun, zero kills until separately refreshed. Strict scoped verification on the adopted `fbc4` source, refreshed compiled mutants, HLD completion reconciliation, prepare and integration, and all final native, Word, hash49, CI, SemVer, full verification and sprint review riders remain pending. No feature completion, status transition or dependency credit follows from this review. INT performs the final pass.

END OF PASS. Return to INT.
