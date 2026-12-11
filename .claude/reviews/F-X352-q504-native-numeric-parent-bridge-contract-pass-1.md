# F352 Native numeric-parent bridge contract, independent pass 1

Defects: **0**. Smells: **0**. Nitpicks: **0**.

## Scope and authentication

Reviewed q524's bounded proposal, not implementation or API availability. I authored adjacent held-input facts and the comments storage proposal. Those are comparison inputs, not independently recertified here. I did not author this numeric bridge contract.

Read HND first, then the full contract and pins. Authenticated all three MANIFEST members and all nine directly named ordinary inputs by length and SHA-256. The contract is `d509ccf45d4c82cba178ee6dbce6317d5518d96eabe825bcd51e9f58b490ee0e`. The manifest is `4aa93e10641335ea32a9b10ee6566c9fb8a05adc5faf7e825e56fe60d86bfe21`. Mutable authority observations are labelled historical context, not immutable current-source assertions. No predecessor manifest recursion was used. The output was absent and untracked before writing.

Source abbreviations below resolve to these authenticated files:

- NF: `/private/tmp/s961-f352-model-acquisition-current1/crates/rdocx/src/field.rs`, `958aff38`.
- ND: `/private/tmp/s961-f352-model-acquisition-current1/crates/rdocx/src/document.rs`, `6ba15d67`.
- LD: `.claude/scratch/F-X352-q539-model-acquisition-cfgtest-source-prep-20261122/prepared/crates/rdocx-oxml/src/document.rs`, `d98fed52`.
- LT: `.claude/scratch/F-X352-q504-causal-index-source-prep-20261121/prepared/crates/rdocx-oxml/src/text.rs`, `25880bab`.
- Contract: `.claude/scratch/F-X352-q504-native-numeric-parent-bridge-contract-20261122/CONTRACT.md`.

## Assessment

The proposed coordinator preserves the actual ordinary tail. NF:21069-21114 first applies cache/dirty updates and advances the update index, then visits instruction and cached children, then performs the fallible typed-run setter. Only afterward does it evaluate `update.is_none() && !field.cached_fields_in_source_order().is_empty()`, conditionally refresh and unconditionally normalize. Contract:23-44 preserves that boolean, recursion and Result order. Its boolean is the existing semantic branch, not a replacement policy switch. Newly fallible refresh can prevent an unvisited normalizer, with that error frontier explicitly disclosed.

The ordinary/scoped work distinction is substantive. LT:6748-6759 obtains the normalization plan before creating local `WordOperationWork::model_field`, while LT:6761-6774 uses supplied scoped work. Contract:27-40 retains the ordinary body and its local old-work timing under the inherited numeric parent. It expressly rejects substituting the operation's template work or invoking a template preparer merely to obtain transport. Sharing only the already initialized numeric owner does not intrinsically require a frozen/current Field pair. This does not weaken actual Source membership requirements.

The proposed private propagation counts in Contract:46-59 match the named signatures and their recursive route. In particular NF:21027-21047 clones a current run, completes the child Result and then calls `replace_accepted_run`. NF:3184-3219 and NF:18092-18145 establish the evaluator-to-paragraph route. The operation remains a reborrow, not a reference stored in a Field, evaluator or loop-local physical record. Contract:61 correctly leaves earlier dirty flush, projection, textbox, REF and later related-story semantic joins unresolved rather than claiming that the final tail alone covers them.

The accepting-boundary arrangement is coherent as a proposal. NF:3409-3417 currently clones and flushes the candidate, obtains the update Result, and prepares/reopens and commits only for nonzero updates. ND:31285-31294 consumes the candidate and propagates preparation/reopen errors. Contract:75-83 preserves those reached old Results before final numeric acceptance, requires zero-update finalization without inventing preparation, and ends receiver loans before commit. The optional preparer operand is explicitly mandatory Some on this selected route. Independent callers and all downstream joins remain a named source stop. This is not an implemented callability proof.

The additional finalizer is not falsely equated with `finish_source`. LD:7730-7737 checks the Source operation identity, and LD:8578-8581 calls that check and extracts bytes. Contract:81 proposes a distinct short sticky-state query, without consuming or minting Source or granting input credit.

The most important unresolved boundary is retained honestly. Contract:65-69 does not claim an existing MODEL initializer, empty-source substitute or scalar-capacity grant. It identifies the conflict between a once-initialized MODEL holder and later Source capture C/limit updates and requires a real activation/lifecycle decision. The proposed public coordinator and finalizer still need explicit API/HLD/SemVer selection. Contract:87-89 also retains real refusal controls, whole-forest eligibility and complete earlier/later semantic transport as prerequisites.

## Disposition and limits

No finding in this bounded numeric-transport direction. It is suitable for the next explicit contract-selection decision with its stated initializer, activation and callee stops. It does not close those stops or approve a provider, exported context, complete Native forest or source-ready implementation. No source was changed and no compiler, test, allocator-failure or runtime evidence was produced. The pass ends with this report.
