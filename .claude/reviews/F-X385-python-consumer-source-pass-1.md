# F-X385 installed Python consumer source pass1

**Verdict**: 1 test-contract defect, 0 smells, 0 nitpicks. Static assessment only, no installed qualification.

## Frozen scope and actual API

Read the source49 HANDOVER first. The previously independently authenticated bare-list manifest `8f13e147c69d8b22fcc045c210e32fd8968201cc33e678c71187d9d95d388140` retains both complete test_core.py images and their exact forward/inverse diff. This review uses only the added F385 function at frozen `test_core.py.fixed:26512-26581` and its existing helper/binding dependencies. No live author edits, Native source re-review or test execution is included.

The one parameterized function creates three public cases, Run/Word/Character. With F385_FIXTURE_DIR it reads the matching inline Native original/edited files. Its fallback uses the existing Python public image factory and preserves package entries, body envelope, actual drawing and zero/one final section before normal open. The existing `_one_pixel_png` at:1478 constructs CRC/zlib RGB data. Existing `_body_images` at:1492 reads actual body relationship targets/media bytes. The new function does not invoke a future private API.

Public call signatures are compatible with current bindings: checked picture dimensions at `crates/rdocx-py/src/document.rs:16859-16880`, compare at:15256 and the public stub's granularity keyword at `crates/rdocx-py/python/rdocx/_rdocx.pyi:1223`. revisions returns real story revision snapshots at `crates/rdocx-py/src/document.rs:17312-17332`. accept_all/reject_all use counted mutations at:17336-17341. Python tuple diagnostics are not mistaken for a count. No absent-method or syntax finding is supported.

## D1, independent pending-count/kind and drawing-identity oracles are missing

Citation: frozen `test_core.py.fixed:26565-26581`, especially nonempty revisions at:26566, actual-derived count at:26571-26572 and destination checks at:26575-26578. The governing requirements are `.claude/plans/F-X385-design.md:158` for A7 actual revision kinds/counts,`:163` for A12 no analysis identifiers in public output, and`:199-200` for actual relationship identities and installed public destinations.

The current test requires only a nonempty pending revision tuple, then obtains its expected resolution count from that same actual tuple. It does not independently constrain the expected pending kinds/counts for the frozen input and mode. Exact final text and absence of later revisions do not establish those pending facts. Likewise `_body_images` compares media payload bytes but does not inspect wp:docPr identities or prove that normalized identifier0 never enters output. Recomparison uses the same product normalization, which intentionally canonicalizes drawing IDs and is not an independent nonzero-ID oracle.

Add bounded independently expected pending kind/count assertions tied to the actual fixture/mode, plus qualified pending/reopened drawing and relationship checks that reject leaked analysis identifiers. Retain exact text, media, both choices, count-to-resolution agreement and repeat comparison. Inspect the retained complex Field alongside those physical output checks rather than relying only on the visible suffix1. No binding/API change or generic new validator is needed. This is a source-level missing-decider finding, not an observed Python failure, actual leaked identifier or claim that current product output is corrupt.

## Existing coverage and unverified applicability

The existing new function independently checks literal Before.1/After.1 text for both reopened choices, zero remaining revisions, edited operand bytes/revisions, exact body media and real second comparisons. These are useful source assertions. They do not establish that any installed package executed them. It covers inline inputs across three modes, not all Native anchor/related/negative matrices. That bounded selection does not imply whole-API coverage.

The Native179 runtime's30 exported packages are available evidence inputs, not an installed interpreter/extension binding or per-file provenance join established here. The function has only recorded AST validation. Future actual installed qualification must authenticate chosen inputs and current source/extension/interpreter identity, execute the intended selection and preserve raw Results. Held-handle, public refusal, related literal destination and other whole-feature obligations remain separate and pending. No package was imported or executed by this reviewer.

Only this report was written. No source, test, plan, scratch, Git, target, compiler, installed module, executable or product operation was changed or run. Review END and lease released.
