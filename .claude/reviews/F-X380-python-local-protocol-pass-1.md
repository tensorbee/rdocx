# F-X380, Python LOCAL preparation and Native data driver, pass 1

**Reviewed**: Immutable prep2 manifest `06e59cb1e508d0a767a8bc9ce7b5fdb7216e605bf3712556ee5d4269b6a817da`, nine payloads, plus the preserved prep1 protocol/input provenance and affected actual binding/source callees. This is readiness and candidate-source review, not LOCAL approval.

**Verdict**: 2 defects, 0 smells, 0 nitpicks.

## Identity and independence

Root assigned a candidate authored by a different agent. All nine prep2 and six prep1 payloads authenticate. HANDOVER SHA-256 is `765e6de48cb056c5262a77afb8eaa5b2141a4694509b57b4477e66468825ee76`. Removing the one exact NATIVE-ADDED.rs block from candidate `b9ac8f5f` restores the complete frozen phase8 document `a74bf294`. No existing carrier text is changed.

All70 package INPUTS authenticate against their own hashes and the actual phase8 manifest `1223c39a3dd4cd34ccfe2c4d86b112ff2478f65af231deafc72c5faeb9c8f28e`. These are inputs, not saved Native outputs. Binding/lower-source pins match. The packet's older plan pin `e0a07ad8` is an exact prefix of the current plan, with subsequent rulings including Q1398 retained. Current Source11 control limitations are not replaced by phase8 evidence.

## Defects

### D1, refusal checks do not observe the candidate that received the call

`.claude/scratch/F-X380-python-local-prep2-20261129/NATIVE-ADDED.rs:87` clones host into candidate and `:91` calls candidate.import_fragment. Lines93 through103 then check only the separate host and donor. The refusal branch at `:104` checks the exact error and continues at `:120`, without inspecting candidate's package, model, identifier, style or numbering state.

The untouched host can remain exact even if a failed import mutated its receiver candidate. This leaves the promised candidate atomicity unproved. DERIVATION.md:37 explicitly requires a failed candidate to preserve its package/model/identifier state, and REQUEST.md's six-success/three-refusal paragraph claims both actual receiver/candidate atomicity assertions.

Before calling import_fragment, retain the actual candidate's relevant state with existing accessible model/backing and package observations. For each real Err compare that same candidate to its immediate input, including the promised model/allocation state, while retaining existing host/source checks and exact cause assertions. No new test API, blanket error acceptance or product change is needed. This is a coverage discrepancy, not an observed product mutation.

### D2, effective-default assertions claimed by the derivation are absent

`.claude/scratch/F-X380-python-local-prep2-20261129/DERIVATION.md:11` says the driver independently asserts absent input docDefaults and absent imported direct ASCII/HAnsi/size values. The complete candidate does neither. It asserts the policy flags at NATIVE-ADDED.rs:84, then checks selected story style/numbering semantics from `:167` onward. Those are different predicates and do not establish the advertised main-body effective-default checks.

This matters because the aligned binding policy intentionally enables preserve_source_effective_defaults, unlike the earlier bare-policy phase8 route. Keep that real route. Either add the specific source-bound input and imported-run assertions using existing typed/qualified XML observations, or accurately classify independently authenticated static facts and the still-unperformed checks in the derivation. Do not claim assertions absent from the source. No need to invent a fallback font, run a new calibration or weaken default preservation. This finding does not assert that the frozen packages actually contain docDefaults or that the implementation introduces formatting.

## Smells

None found.

## Nitpicks

None found.

## Caller, oracle and protocol assessment without further findings

The selected call chain matches the public Python insertion binding: exact byte-opened operands, physical body0/end selection, false final-section inclusion, staging clone and General import_fragment with for_insert_document. See `crates/rdocx-py/src/document.rs:14491` and `.claude/scratch/F-X380-python-local-prep2-20261129/NATIVE-ADDED.rs:68`. Rust's separate body-only insert_document is not substituted. Frozen phase8 document.rs.phases8:1444 confirms omitted policy disables numbering reuse while every option enables source-effective-default preservation and leaves native_body_only false. Empty/bool and Python held-handle publication behavior remain distinct prospective binding checks.

The six option rows and three exact refusal causes are literal. Setup must succeed before a Result supplies semantic evidence. A changed constructor/cause or unexpected assertion stops later cases. The sole test and full-document insertion are concrete and statically callable in the existing tests module. No compilation or actual selector registration was inferred.

The remaining C-EQUIV full parsed CT_Style equality, serialized abstract/instance equality and exact physical owner/relationship identity predicates are openly unqualified in DERIVATION.md:19, `:25` and `:27`. Their absence is readiness debt, not a manufactured additional defect. G numeric0/1 and C-RENAME41/8 remain source-derived predictions under the stated max-plus-one allocation path, not IDs borrowed from a differently configured output. The DATA_ONLY_NOT_LOCAL_GREEN labels correctly prevent observed identities from becoming a passing acceptance oracle. A subsequent independently frozen strict literal table remains required before paired Native/installed acceptance.

The semantic checks retain qualified references, exact selected multiplicity, style properties, numbering text/override, opaque atom and hyperlink target custody, old header/footer bytes and saved/reopened packages. create_new protects output paths. These do not establish pending strict allocation identities or Python held-handle behavior by themselves.

The prospective protocol requires successful actual build-finished and exact manifest/target/profile/features before copying/hashing the lib test artifact, a completed positive exact catalogue before the body, and pre/post source/config/input guards rebound to the applied successor. The installed proposal separately requires actual interpreter, wheel, RECORD, native-extension path/hash and no source-shadowing proof, with offline pytest availability checked rather than assumed. None of those identities currently exists as observed evidence. No installed build, import, wheel installation or test was performed in this review.

Public JSON template calls remain separate from private Some/Bytes, rich and formatter obligations. This nine-input Native successor does not claim those APIs exist in Python or replace their original acceptance. Q1398's real scoped acquisition sequence remains a separate control obligation.

## Readiness disposition

Resolve the two concrete source/protocol discrepancies before treating this candidate as ready for its proposed data-only qualification. Then Root can select a bounded input/predicate qualification grant or require independent static closure of the remaining predicates. No data-only body0 can be retrospectively upgraded to LOCAL.

The strict expected identity image, actual matched Native outputs, tracked Python carrier, installed artifact/interpreter/test proof, added Source controls, sensitivities/restoration, scoped verification, full independent microscope, integration and genuine SAME-INPUT Python LOCAL remain due. Final gates and F374 dependency conditions remain unchanged. Only this review file was written. Review ends here.
