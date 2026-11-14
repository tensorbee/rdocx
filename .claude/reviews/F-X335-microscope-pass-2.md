# F-X335, all aspects, pass 2

**Reviewer**: independent Codex agent `/root/contract_334`, invoked by the Codex INT.
**Reviewed**: the frozen working diff on `work/f-x335-codex`, Base and HEAD `910eddaaed99c5fef487015d5a087943b8a387ba`, in `rdocx-s961-f-x335-claude`. Six tracked files, 840 insertions and 81 deletions. The preserved pass 1 review is untracked evidence and is not part of that diff.
**Diff SHA-256**: `227095053dd84436bb9107f9347892a506c4f126d2d4235fcb414529227d603d`.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Contract and source identity

The worker plan is byte-identical to canonical approved commit `73ffd9f3`,
SHA-256 `ba17543fbd1162e9631dda48c08b330911a20e92375c5580b00ad9d6fff7217f`.
The worker progress acknowledges that revision, the approved D1/D2/S1 scope,
the Semver reconciliation and the LOCAL provider gate. Canonical sprint records
show F-X335 in progress with codex ownership. F-X330 is its completed provider.

All six source hashes and the complete binary diff were independently checked
against `/private/tmp/s961-f335-codex-opt1-logs/REVIEW-SOURCE.json` before and
after the focused challenge. Product `markdown.rs` remains `9bb2300a`,
`rdocx-html/src/lib.rs` remains `ca7f8bc9`, and the actual regression source is
`bd02b756`. The INT remained stopped as worker writer throughout this pass.
No product source, test, plan, HLD, status or commit was changed by this reviewer.

The approved contract, its cited HLD 10 Markdown paragraph, the HLD impact list,
the full product diff and the extended regression assertions were reviewed.
The changed HLD 10 and HLD 14 text matches the approved intent. The Semver text
now explicitly includes ordinary-run and hyperlink Unicode output changes,
while keeping A5's original matrix counts historical. The accepted HTML-import
trade and F-X344's ownership remain explicit.

## Pass 1 dispositions

| Finding | Review disposition and evidence |
|---|---|
| D1, differing whitespace classes | Addressed. `crates/rdocx-html/src/markdown.rs:1457` tests U+000B, U+0085, U+2028 and U+2029 before the general whitespace arm and supplies both Whitespace and Other readings. Every reading must hold before a delimiter form is accepted. The committed test covers both sides, marked contents and named shapes. K17 actually compiles, executes and fails 864 modeled-reader cases. Actual cmark-gfm mutant/sweep readings independently expose the same classification fault. |
| D2, alphabetic symbols | Addressed. The four circled/squared Latin-letter ranges precede `is_alphanumeric` and supply Punctuation and Other readings. The test includes endpoints from every range, ordinary runs and fields. K18 actually executes and fails 667 pulldown cases, including `a**Ⓐ**a`. |
| S1, no committed K16 discriminator | Addressed. `crates/rdocx/tests/regression_test.rs:404805` and `:404814` hold the actual empty complex field and empty insertion inside a hyperlink. K16 fails six of those committed cases at the semantic vector assertion, including literal `**a****b**`, `*a**b*` and `~~a~~~~b~~`. |
| Nitpick 1, fallback documentation | Addressed. The `render_inline` documentation names the underscore rung before HTML. |
| Nitpick 2, owner inventory in documentation | Addressed. `crates/rdocx-html/src/markdown.rs:1261` names the field, control, insertion, smart-tag, custom-XML, empty-hyperlink and break boundaries. |
| Nitpick 3, function alias | Addressed. `Span::delimiter_character` is a direct method at `crates/rdocx-html/src/markdown.rs:1232`. The alias is gone. |
| Nitpick 4, A12 identity | Addressed. `crates/rdocx/tests/regression_test.rs:405158` checks the ordered per-character bold and italic tuple for all three imported characters, plus both dropped-HTML diagnostics. It cannot pass by moving bold to another `a` or losing the first character's italic. |

## Acceptance evidence inspected and consumed

The 22800-case test was read, including XML construction, the 7260-case original
matrix, seeded random leg, genuine S1 owners, Unicode matrix, in-memory U+000B
legs, named exact forms, independent paragraph alignment and A12 import pin.
Expected text and marks come from the authored items, not the writer output.
Whitespace-only cases retain their positions through `read_one` at
`crates/rdocx/tests/regression_test.rs:405068`.

The modeled cmark classification leg at
`crates/rdocx/tests/regression_test.rs:405080` is explicitly a model, not an
actual cmark execution. Its private-use substitution has no collision with the
fixture alphabet. It is complemented by the recorded actual cmark-gfm sweeps.
U+000B goes through the native in-memory run API because XML 1.0 package input
refuses it. The reconstructed case 840 forms remain disclosed as reconstructions.

Consumed actual results were inspected at their assertion sites and source
identities, rather than inferred from successful wrappers:

- The real regression binary reports six passing tests on the fixed source.
  The corrected Base run reports five passing controls and one failed test,
  with 7121 of 22800 cases losing emphasis. The earlier setup run with only
  five controls remains invalid RED evidence and receives no credit.
- All 28 fixed-source validator logs across fourteen spaces were rehashed
  against `SWEEPS-VERIFIED.json`, and their actual checked/failing lines were
  verified. They report zero failures under both readers. The declared
  touching-code exclusions remain F-X337's, with their skipped counts visible.
- The eight original output differences match the recorded pass 1 values:
  inline 925559, 2614241, 1221884 and 853532, and zero-width 377683, 76626,
  90201 and 251622. The new spaces retain actual prior-source and Base failure
  witnesses. Input generation and both judge implementations were inspected.
- All eighteen body mutant logs were rehashed and checked for actual test
  execution. Seventeen fail semantic or exact-form assertions. K8 passes as
  the approved rendering-equivalent control. K16, K17 and K18 fail at the
  intended invariant, not compilation or fixture setup.
- Default-profile controls report rdocx-html 15/9/1, lib 26, regression 43 and
  CLI 129 passing. Scoped fmt and strict all-target/all-feature clippy passed.
  The seven Markdown samples remain unchanged, the hash harness reports all
  49 entries matching, prose reports zero violations and 26 adapters match.

Default-profile partial campaigns and the complete, consistently optimized
semantic campaigns remain distinct. Neither supplies timing or RSS acceptance.
The unused cleanup globs produced retained NOMATCH errors and left dumps in
place. Those errors are not treated as successful cleanup, and do not replace
the individually checked build, test and validator results. Final source
restoration was verified independently.

## Independent focused challenge

A fresh `git archive 910eddaa` export with the exact frozen diff was created at
`/private/tmp/s961-f335-mic2-codex/export`, using its own exclusive target.
Only that scratch export received the extra challenge module. Cargo used an
absolute manifest path, toolchain 1.97.1, `--locked --offline --jobs 2`,
`RUST_MIN_STACK=8388608`, and identical TEST/DEV opt-level 1 configuration.
The challenge adds no performance or native application claim.

The new 4949 cases cross plain paragraphs, headings, quotes, bullets, numbered
items, one-paragraph cells and two-paragraph cells with eleven disputed Unicode
representatives, all seven nonempty mark sets, ordinary/simple-field/hyperlink
holders, and both S1 empty-link owners. They challenge block decoration and
cell rewriting after the shared inline policy, rather than repeating the broad
sweeps. U+000B's native API path is consumed from the existing committed test.

Both actual readers reported zero failing cases out of 4949. The pulldown
reader is the identified 0.13.6 judge. A separate HTMLParser-based checker read
actual cmark-gfm output, with binding 2025.10.22 and library 0.29.0.gfm.13,
tables, strikethrough and raw HTML enabled. It compares every non-whitespace
character and its actual strong/emphasis/strike/code marks. Source, input,
reader and result identities are retained in `challenge-identity.json`.
`evidence-authentication.json` retains the independent source/log checks.

## Defects

None. Zero defects found.

## Smells

None. Zero smells found.

## Nitpicks

None. Zero nitpicks found.

## Not found

- **Correctness and contract**: the fallback ladder, hard owner boundaries,
  close/reopen rejection, narrowed carried opener, Unicode class unions and
  empty-link collection agree with the approved contract and its consumers.
  Ordinary runs, links, fields, accepted controls/revisions, headings, lists
  and table cells reach the same policy. No second copied emphasis policy
  was found in the affected Word Native/Python/WASM/CLI paths.
- **Panics and termination**: the initial segment is never popped. Every span
  closes before escalation, span ranges remain inside the boundary vectors,
  and HTML is terminal. Each boundary has at most three enclosing spans,
  with each span moving forward through at most two fallback steps.
- **OOXML and preservation**: no OOXML parser or serializer changes. The
  exporter consumes the existing accepted view and does not publish XML or
  mutate the document. Namespace, schema-order and retained-XML rules are
  unchanged.
- **Structure**: Form replaces one boolean with three concrete states in the
  existing file. There is no new trait, generic, module, file, crate, feature
  flag or forwarding-only wrapper in product code.
- **Tests and provenance**: no claim that a modeled reader is the actual
  oracle, that an expected mutant assertion failure is a build failure, or
  that partial default runs completed. The declared import trade is pinned
  precisely and remains assigned to F-X344.

## Preparation metadata

The approved plan's Codex reconciliation still says the document sweeps, exact
differences and K1 to K18 remain pending until their results are recorded.
Preparation should replace that stage-specific pending sentence with the actual
completed campaign facts and tick the applicable local checklist. Preserve the
failed/invalid attempts as historical evidence, keep the plan approved, and keep
all final rider debt pending. This factual reconciliation changes no reviewed
product, test or HLD intent.

## Remaining final acceptance

This is a clean local implementation review, not final sprint qualification.
The actual integrated-source sweep/oracle rerun, restored pinned cmark executable
leg, Python/binding and WASM consumers, hash/full-union gate and all named final
riders remain pending under the approved plan. The LOCAL provider checkpoint
may consume this review only through the normal prepare/integrate workflow.
No final delivery, native acceptance, merge, tag or publication is authorized
or claimed by this review.
