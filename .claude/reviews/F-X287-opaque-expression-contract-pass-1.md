# F-X287 opaque-expression contract, pass 1

**Reviewed**: The complete source-only v8 D5 proposal and its separate root-cohort erratum, current pinned producer/caller paths and retained actual local receipts. This is design-escalation review before a v8 patch, not implementation approval or execution.

**Verdict**: 0 contract defects, 0 smells, 0 nitpicks in the proposal as corrected by the cohort erratum. The existing source D5 finding remains open until an applicable implementation is reviewed.

## Defects

None in this proposed scope.

## Smells

None.

## Nitpicks

None.

## Dependency invariant and policy boundary

The proposed paired predicate at `/private/tmp/rdocx-s961-f287-implementation-1/v8-opaque-expression-proposal/PROPOSAL.md:11` retains the existing exact endpoint, complete persisted identity, part and MainBody role checks first. It replaces only the root namespace dependency proof. Paragraph orphan matching and real relocation closure remain unchanged.

The changed-prefix union at proposal17 covers additions, removals and rebinding as actual Some/None differences. Any possible literal QName or bare prefix reference necessarily contains that prefix's decoded spelling. Testing substring occurrence is a conservative superset independent of unknown operators, token boundaries, Unicode NameStart or multiple colons. Thus -q:Thing, foo::q:Thing and the digit/dot/hyphen forms no longer require an invented QName-list grammar. Entity spelling is decoded before the test. Effective endpoint-local scope keeps an unchanged local q binding independent of ancestor q changes. A prefix absent on both sides cannot introduce a binding difference, so no unbounded enumeration of possible unbound names is required.

The changed-default rule at proposal18 explicitly declines to prove a nonempty unknown value independent of a changed default namespace. Known actual Word id/name stay exact scalar fields, and actual element/attribute QName meanings remain separately checked. This is a conservative identity proof. A substring false positive may send an uncertain case through existing collision reconciliation, but does not reject XML syntax, reinterpret a foreign schema, gain an owner, change a Source allowance or license a new fallback after a mandatory error. The positive unused-declaration guarantee remains limited to declarations excluded by this conservative proof, as proposal21 explicitly states.

The existing concrete consumer at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x287-codex/crates/rdocx/src/comparison.rs:6478` calls root metadata identity during ownerNone reconciliation. The current helper pair is at6301 and6388. The proposal replaces that collector and sole production call, preserving all prior validation and the existing false-result branch. The actual source-scope and relocation behavior at worker `crates/rdocx/src/revision.rs:2483` and2498 remains authoritative. It preserves inherited bindings used only in opaque values. Decoding/source/span errors remain Result propagation rather than a new syntax whitelist. Nothing in this review approves deleting unknown attributes or changing accepted namespace grammar.

## Finite cost and lifetime

Proposal23 bounds temporary work by actual source scopes and opaque values. It does not generate every possible QName suffix, retain a new namespace cache, add an epoch or restart a required reader. The two actual source trees are parsed in the specified left/right order. Existing full validation, first-error ordering and publisher/source checks remain required. The implementation still needs to preserve the stated order rather than using the proof to skip existing work.

The cost is conservatively proportional to changed effective prefix names times decoded unknown values scanned, plus existing tree/scope preparation. Its string lengths and scope cardinality come from the admitted inputs. Temporary union/scope/value storage and allocator behavior are not measured. Finite source bounds do not prove CPU or RSS acceptability. Existing resource ceilings and final performance/memory qualification remain unchanged.

## Discriminators and affected cohort

Proposal31-33 specifies actual parsed endpoints and the real root predicate for expression, multiple-colon, bound/unbound, XML character-reference, Unicode-prefix and local-shadowing controls. Exact own endpoint bytes and unrelated QName/default facts stay fixed while the selected inherited binding changes. A later generic refusal cannot mask a wrong predicate. The positive unused-prefix case keeps the distinction from reinstating the old entire-scope equality.

The separate `/private/tmp/rdocx-s961-f287-implementation-1/V8_ROOT_COHORT_ERRATUM.md:3` correctly supersedes proposal35's one-case/43-unrelated wording. The proposed affected cohort is exactly the extended root lib case and the existing public root unrelated compare/append integration case, with a two-artifact producer. The public case is an actual consumer, not an optional extra campaign. Reuse of the remaining42 outcomes requires explicit source, branch and caller applicability after the exact patch is frozen. This review does not assert that unwritten patch or controller has already supplied that proof. Successor affected checks and Clippy remain due.

Correctness/contract: 0 findings. Panics: 0 findings in this proposal. OOXML: 0 findings. Tests: 0 findings after the erratum. Structure: 0 findings. No additional API, format, file, module, dependency, cache family, field, parser policy, source budget or metric change is selected.

## Authentication and truthful evidence

Manifest SHA256 is `37e19fb4efb9ad2a2460f1a3631bdf70a0bd23a278fab5c07816a0594b6bee13`. Both members authenticate, including proposal `98d2261937bedfa219240a5cd6d96fefdde487db0269d2db687d03468e0c7100`. All246 source/evidence pins match actual files. The separate cohort erratum hashes to `003b6a26625b4ff12490253b279a4d3a4cecf7aaa415f439cff99a3b4c570892`.

The retained v6 integration membership records38 PASS and exit0. Its six-lib child records5 PASS and1 FAILED/exit101. V7's affected root lib records1 PASS/exit0, with actual Native/binding all-feature check and strict Native Clippy0. These compose the reported44 current logical outcomes only with their stated source applicability. They do not erase the original v6 failed root prelude or pass4's later opaque-expression source finding. No new v8 test or product result exists here.

No code, proposal, plan, controller, source, fixture or tracker changed in this review. Original45A/14G, Q28 and public/native/SDK/typing/package/WASM/hash/full acceptance debt remain. Root must separately adopt the exact technical scope and authorize code/runtime. Return control after this report.
