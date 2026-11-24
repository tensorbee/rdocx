# F-X386, all aspects, pass 1

**Reviewed**: complete frozen8-file working diff,3090 diff lines,2555 additions and75 deletions, branch work/f-x386-codex at claimed Base8905ebad93b1210475d7d5a2625542f1970d9577. Both shared execution rows are in-progress with owner codex. All21 freeze members authenticate against manifest `b2b6c613085c03fd372da41f8c680a7e81da36813806321f7c8252800e9a0161`. All8 beforeimages match the claimed Base and current files match the fixed images.

**Verdict**: 4 defects, 0 smells, 0 nitpicks. D1 is the already registered Q831 blocker. D2-D4 are missing required test domains, not claims of a demonstrated product failure.

The full approved plan, publisher policy and Q183/Q184/Q189/Q815-Q818/Q821/Q822/Q825/Q827/Q828 amendments, all4 HLD changes, production callers and added tests were reviewed. No source or test was changed.

## Defects

### D1, Q831, added opaque-numbering Native test does not compile

`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x386-codex/crates/rdocx/src/comparison.rs:26753`

The new test calls document.clone(), but Document supplies no such method. Root reports the actual Native23 CHECK101 at this line before build or body execution and has already registered Q831. This blocks qualification of all3 newly added Native bodies, not the historical20. Apply the separately adopted actual package-clone/from_package reconstruction, preserving both independent resolution directions and all zero-selection/source/model assertions, then require successful affected compilation and execution. Do not allocate a second finding ID for this known defect.

### D2, successful mixed opaque composition is missing from public consumers

`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x386-codex/crates/rdocx-py/tests/test_python_docx_parity.py:1918`

The21 installed lifecycle combinations contain only bold, absence and empty property forms. The2 opaque cases at :2004 only assert atomic refusal. The CLI matrix has the same simple successful cases and opaque refusals (`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x386-codex/crates/rdocx-cli/tests/integration.rs:10569`, `:10736`). Neither carrier exercises the mandatory compatible both-present bold/X to italic/Y case that must successfully publish italic plus ORIGINAL root/opaque source and resolve to literal projected destinations. A4/A11 explicitly include installed Python and CLI, not only Native (`.claude/plans/F-X386-design.md:246`, `:260`). Refusals cannot substitute for that compatible positive.

Add the actual mixed-source positive to both existing public carriers. Inspect pending current/prior qualified root attributes, opaque payload and effective bindings, original formatting diagnostic, Accept/Reject, pending/resolved save/reopen and repeat actual revision emptiness against the literal policy-projected destinations. Keep input/held-state and untouched neighbor checks. Preserve the unmatched Insert distinction where a chosen granular fixture actually contains such owners. A successful Native test alone does not exercise public publication and serialization boundaries.

### D3, nonempty numbering return never reaches the new validation in the test

`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x386-codex/crates/rdocx/src/comparison.rs:26396`

The direct numbering control has an empty retained case and one retained subtree containing a selected malformed rPrChange. The latter intentionally fails the OLD exactly-one-prior check, as asserted at :26422. Thus it never proves the new selected-owned marker validation after SUCCESSFUL nonempty retained rendering. A variant that skips only that nonempty-path validation would not be rejected by these two cases. Q184 and C11 require both direct return forms, alongside the distinct earlier-error control (`.claude/plans/F-X386-design.md:198`, `:282`).

Retain the old-error case. Add a genuinely admitted valid nonempty retained sibling so retained rendering succeeds before the selected numPr/ins owned-state envelope refuses. Pair it with plain/foreign or unknown-version marker positives showing successful empty and nonempty returns with exact preserved remainder and counts. Keep the opaque numPr/del zero-selection control under Q828 and do not widen its grammar. Assert the precise new error and complete unchanged state, separately from the old prior error.

### D4, generated prefix collision selection has no regression discriminator

`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x386-codex/crates/rdocx/src/comparison.rs:22450`

The new producer selects fresh rdocxPr and mc names against parent and retained subtree context. Current new tests use x/y opaque bindings and imported q/alias state spellings, but none generates a state while the preferred rdocxPr or mc prefixes are already occupied by a foreign binding used by an opaque QName or existing MC token. Imported foreign-state negatives at :26120 do not call this new collision branch. The approved persisted grammar and C10 require actual collision-safe local MC/QName behavior (`.claude/plans/F-X386-design.md:48`, `:281`).

Add one source-qualified generated-state control with actually used inherited and child-local preferred-prefix conflicts, including existing MC tokens/opaque QName dependencies. Require fresh expanded state and MC attributes without shadowing the old meanings, exact preserved opaque content, pending save/reopen and both resolved destinations. Keep a compatible ordinary positive. This is required coverage of the new producer, not a proposal to change its current algorithm or add a parser.

## Smells

0.

## Nitpicks

0.

## Not found

No additional product correctness, panic, OOXML or structural defect was established. Physical absence, Empty/model None and paired/model Some remain distinct in the source-correlated producer. Both paired inserted publications pass the independent edited property source, apply original unsupported projection and preserve the original prior separately. The successful non-delegated diagnostic is emitted once after publication, with existing ignore guards. Actual unmatched Insert/None retains its own selected shell and is not given fabricated original authority. Both granular equal/clone consumers pass real left/right source views.

The resolver decodes only selected expanded owned state, checks the physical run/rPr/rPrChange lineage and unique prior, and preserves prior/descendant/retained errors before the new conflict checks. CurrentAbsent removes only a proved empty owner without authored obligations. CurrentSelfClosing preserves the opening and namespace obligations and refuses meaningful remaining payload. PriorAbsent uses the shared protected-source residual on the actual selected property view, retaining nested unknown attributes/events and omitting only selected change plus outer ASCII separators. It does not use typed equality as opacity proof. Direct numbering selection remains ins-only, with opaque del unchanged. Unselected and foreign/unknown-version source keeps legacy behavior.

All changed call sites, selected state storage and source-lifetime roles were inspected. New traversal is bounded to the correlated physical run/property and selected owner, with no new all-story parse, public API, model field, generic, trait, module, wrapper framework, parser allowance or baseline. Existing checked publication machinery and staged commit remain authoritative. No resource experiment or unrelated investigation was performed. Final resource qualification is not inferred by this source assessment.

The HLD04/10/12/14 edits express current intent and retain final compatibility/Word obligations. Generated MC Ignorable is not represented as a guarantee that Word preserves the private state. Actual Word16.115 pending-save retention of ALL3 state values remains mandatory and unobserved.

## Evidence and limits

Authenticated95 ordinary members of the finite Native/public evidence packet, manifest `7239baad34ffc07c1ef477cae87c38f362975c4f78015411e9f430fcafe8bc80`. Retained receipts report Native20 CHECK/build0 and20 passing bodies, CLI21 lifecycle combinations plus2 refusal rows, and Python23 per interpreter plus1 Q828 zero-selection/held-handle case per interpreter. These are distinct source-bound results. No executable or extension was opened or executed during review. The new Native3 are not passed. Root's later actual Q831 CHECK failure supersedes the freeze's then-UNRUN wording without rewriting its history.

Required meaningful compiled mutants, corrected Native3, affected tests for D2-D4, scoped checks and independent affected successor remain open. Historical current-Base qualified RED and prior fixed results retain their actual source attribution. No source microscope or passing aggregate supplies final schema, Word, supported complete binding/typing/WASM, immutable49hash/seven samples, F286/performance, CI/SemVer or full integrated acceptance. Root owns registration/adoption and remediation after this ended pass.
