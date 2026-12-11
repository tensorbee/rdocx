# F-X287 note custody, targeted opaque-value review, pass 4

**Reviewed**: New source-only challenge to D5's opaque-value dependency collection in immutable successor v6. This is a distinct counterexample review after the ended pass3, not a change to that report. No other implementation aspect was reopened.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. Retain finding ID D5.

## Defects

### D5, opaque expression syntax can hide a possible QName dependency

`/private/tmp/rdocx-s961-f287-implementation-1/native-green-frozen-6/source/crates/rdocx/src/comparison.rs:6343`

The collector cannot prove inherited q unused for an unknown attribute such as `e:expr="-q:Thing"`. Its delimiter predicate retains hyphen, dot, digits and every colon inside the same token. Thus this example becomes one token `-q:Thing`. The single split at6347 gives prefix `-q`, which fails the NameStart test, and the whole token is silently discarded. Likewise `foo::q:Thing` splits into prefix `foo` and local `:q:Thing`, then discards the token rather than observing the possible embedded QName `q:Thing`.

Keep exact start/end bytes, actual marker name/pair/part/role, w and e bindings and the default namespace equal, but change inherited q from one URI to another. Neither example records q in the returned dependency map. `same_root_note_metadata` at6361 can therefore return true at6394 despite the possible opaque value dependency changing. The analogous bound-to-unbound change is also missed. This result follows from the source branches. No fixture, helper, parser, comparison or native action was executed to claim an observed failure.

The gap is not refuted by the QName-list controls. Unknown attributes have no admitted QName-list-only schema restriction. The actual marker reader at4695 identifies qualified Word bookmark endpoints and reads qualified id/name without imposing such a foreign-value grammar. The existing source-context contract explicitly includes prefixes used only in opaque values at `/private/tmp/rdocx-s961-f287-implementation-1/native-green-frozen-6/source/crates/rdocx/src/revision.rs:2498`. The adopted v6 proposal at `/private/tmp/rdocx-s961-f287-implementation-1/v6-source-proposal-2/D5_ENDPOINT_IDENTITY_PROPOSAL.md:7` requires any syntactically possible prefixed name in decoded unknown values, rather than only an entire maximal token that happens to be a QName. A unary expression or axis-like custom syntax can contain such a name. No interpretation of that schema or owner inference is necessary to preserve its potential binding dependency.

The collector must retain possible QName components inside unclassified opaque syntax, or conservatively decline to prove the relevant bindings unused for that syntax. It must preserve actual decoded Unicode names, effective local shadowing, default dependencies and explicit bound/unbound facts. Add the expression-prefix and multiple-colon discriminators against the actual predicate, with exact endpoint bytes unchanged and only inherited q changing. Do not reject those opaque values, rewrite their bytes, expand source authority or classify a general XML/namespace policy change as the fix. A later generic comparison refusal cannot substitute for the independent identity predicate's promised dependency proof.

## Other categories and retained evidence

Smells: 0. Nitpicks: 0. Correctness/contract/OOXML: D5 above. No additional panic, test or structure finding in this narrowly reopened scope. Pass3's constructor-fixed property component, other source observations and earlier finding history are not revised here.

The immutable comparison hash still matches `68512995defcc5b17ea0033d2217571e0cbc43e5448004842371aefad142c8e7`. The approved plan remains `d87375777af4e0635b24bd8112407195c2181398eb9d5b533ddbf03b5998592b`. No moving worker source was audited. Reported later successful scoped children do not exercise these new source counterexamples, and this report neither relabels those outcomes nor claims a product runtime failure.

All old failures and the ended pass3 remain preserved. No code, proposal, plan, controller, fixture, source budget, comparator, threshold or status changed. Original45A/14G, Q28 and native/public/SDK/typing/package/WASM/hash/full acceptance obligations remain intact. Return control for a separate remediation phase.
