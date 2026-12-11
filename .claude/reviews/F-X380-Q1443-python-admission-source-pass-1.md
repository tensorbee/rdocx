# F-X380 Q1443 Python admission, affected source pass1

Verdict: **0 defects, 0 smells, 0 nitpicks**. The Python D0 control now asserts its actual OPC constructor boundary and no longer invents a document or captured setter owner after failed admission. No runtime result is earned by this source assessment.

## Independence and exact scope

I did not author this remediation. HANDOVER authenticates as6440b661738da2715ec9c8e92a04d63220b4976e05c81173b43770d8424c6ebf. All24 payloads authenticate under manifest75c3c175f97b5a9c7369c03e3cbe60163a7355779478f4c69b8d6277fc516c01. Python12ee9227 matches its full image. The actual two written forward/inverse patches reconstruct the exact before/after images.

Only the Python D0 block changes. Every byte before/after that block remains exact, including the strict SAME-INPUT carrier, unique-ID positives/edit/removal/content-type/held assertions and later negative cases. All prior module AST statements outside the affected last function are unchanged. Nativea602a383, tests-only OLDe75cb7a2, production patches and20-route caller matrix are byte-identical to the preceding packet. Field3f1/template834 remain exact. All7188 maps differ only at test_core.py, with consistent355/24/30 projections. Only D0 changes in the18-row control map.

The prior independent1f5e0292 assessment supplies the actual consumer-domain finding. Previous full implementation/snapshot/content-type/Native sub-scope assessments retain their exact unchanged applicability. This pass does not reapprove or execute them.

## Defects

0 defects found.

## Smells

0 smells found.

## Nitpicks

0 nitpicks found.

## Actual fixture and exception chain

The unchanged fixture emits two qualified relationship records with the same rIdInventory into a serialized .rels member. `crates/oxml-opc/src/relationship.rs:244` rejects a repeated parsed ID with InvalidRelationship. The ordinary OPC read therefore fails before the Python document's eager owner inventory or a captured Hyperlink can exist. Live Native duplicate injection after valid construction remains a different supported test setup.

The error chain is concrete: OPC InvalidRelationship displays invalid relationship XML at `crates/oxml-opc/src/error.rs:31`, Native Error::Opc adds its OPC package error prefix, and `crates/rdocx-py/src/lib.rs:119` selects the existing exported PackageError class. The new D0 at `.claude/scratch/F-X380-Q1443-python-admission1-20261129/test_core.py.after:27355` requires PackageError with the anchored exact message OPC package error: invalid relationship XML at from_bytes. It does not accept an arbitrary RdocxError or bypass duplicate parsing to reach a setter.

The fixture source itself is unchanged, so this correction does not weaken wire validity or replace the original70 installed cohort. The old impossible successful-constructor/captured-owner/setter expectations are removed at the precise unsupported boundary, while Native D0's actual live-injected first-ID/read/strict-query/inherited-setter refusal and direct atomicity remain intact.

## Observable preservation and stage claims

D0 hashes the actual bytes before and after the failed constructor. A separately constructed valid receiver is serialized into its complete package-member map before that call and compared afterward. Its held paragraph/run retain their fixed text and its hyperlink inventory stays empty. Those handles are explicitly associated with the unrelated valid receiver, not a nonexistent failed duplicate document.

The controlled stages distinguish fixture creation, before-constructor, expected-package-error and input/unrelated-receiver preservation. There is no failed-document save, held owner, setter, stale state or internal cache claim. The static constructor receives only the immutable duplicate bytes. The new observations neither repair the malformed package nor mutate a captured failed receiver. They are bounded observable invariants, not proof of unavailable private state.

The control-map change truthfully distinguishes the serialized Python constructor refusal from the Native post-construction duplicate state. It does not claim an editor sensitivity kill. Native18 labels, original20 caller roles, unique-ID E0/E1/E2 and every other Python expectation remain required.

## Readiness and pending gates

The successor is source-ready for Root's normal separately granted qualification. Python AST/diff/prose and patch checks are static only. Native source is unchanged, so actual compile/caller/body evidence retains only its preceding scope. No Python constructor result, complete Native control body, new installed artifact or strict6/3 success is inferred.

Fresh deciding artifacts, completed exact positive catalogues, actual bodies and first-frontier disposition remain mandatory. A rebuilt matching installed wheel with its actual member/RECORD/extension checks must qualify the original unchanged strict6/3 and focused new consumer controls. Meaningful sensitivities/restoration, scoped/full working microscope, LOCAL/provider and every final rider remain pending where not actually performed.

Only this review file was written. No source, worker, packet, canonical/status, Cargo, target, Native, installed Python, private package or Word/UI action occurred. END.
