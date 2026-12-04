# F358 FULL13 Q2387 method and recovery review, pass 1

Defects: 1. Smells: 0. Nitpicks: 0.

Independent affected audit of the different author's method2 and Root recovery templates3. Read both HANDOVERs first, both variant handovers, complete current helpers/templates, beforeimages, patches, requests/bindings, source-stage recovery metadata, actual preserved failure log and pinned previous assessments. No helper/template was imported or executed, and the held worker was not accessed.

For citations below M is `.claude/scratch/F-X358-Source17-fullWIP13-affected3-RED-GREEN-preparation2-Q2387-20261204` and T is `.claude/scratch/F-X358-Source17-fullWIP13-affected3-RED-GREEN-root-preparation3-Q2387-20261204`.

## Defect

### D1, sealed historical stop occupies the new finalizer's exclusive failure-output path

`T/ROOT-FINALIZER-STOP.json:2` is already the old finalization's UnboundLocalError record, including its old timestamp and stage-local error. It is a whole sealed member of the new recovery packet at `T/MANIFEST.json:58`. However the new finalizer's exception handler at `T/FINALIZE.py:179` still attempts to create exactly that same HERE/ROOT-FINALIZER-STOP.json pathname. Its create function opens exclusively with x at `T/FINALIZE.py:20`.

Therefore any later Exception during a newly authorized recovery finalization deterministically raises FileExistsError while recording the new failure. It cannot write the new error type, reason or failure custody. The only JSON stop record remains the historical local-stage failure, even when the new failure occurred during a different source/receipt check or after the GREEN restoration write at `T/FINALIZE.py:155`. Shell traceback may still show the exception chain, but the promised new structured stop boundary is absent and the sealed historical record cannot be overwritten. The stated fresh finalization/stop protocol cannot be used unchanged on this failure path.

This finding concerns the new packet's collision between preserved input and future output. It does not challenge preserving the old failed packet or its actual traceback, does not relabel the previous failure, and does not imply that a child has run. No execution or failure injection was needed to establish the exclusive-create collision. A separate remediation phase is required before this report can support a clean method/recovery disposition. No Q-ID is reserved here.

## Authenticated material

Independently authenticated all75 method manifest members, manifest SHA256 02c4f95324b5904c59052bb97afb7f49d93501be2ea1cb8b86ffc10ac7f6e9b7, and all16 template manifest members, SHA256 5ccae56135d48011ef863e48956ccd9c4422ef8bd7f1adc8e5ac13e6415b1f03. All24 original textual PINS and all12 Q2387 input pins match their actual whole bytes. Both variant UNREADY manifests authenticate. Both helper beforeimages equal method1, both Root template beforeimages equal template2, and every complete forward/inverse patch independently reconstructs its exact counterpart in memory. Parsed the helper and template Python only as text.

RED RUN is41260 bytes SHA256 efb3ff83498fc7eb171fb05863760496b13d867b74dc992cf213d22d20a112d8. GREEN RUN is41262 bytes SHA256 414cf7e14e6d1b22dcb5b2f6124ddf921ea2a4e0b382a050cd7bdedf2d966315. FINALIZE is19677 bytes SHA256 c463b491a61519ea68b12a9169e1eba54c37d80a0b18e30d634dddb9a1e5561d. POSTAUTH is whole-byte unchanged,11654 bytes SHA256 96af47a8e9f64f3722322d6e3cbe4a4afd688e779cdb4970d034609d5f6506e1.

## Affected method assessment

Each actual RUN differs from the reviewed method1 by exactly one statement's index-stage local rename at `M/RED/RUN.py:221` and `M/GREEN/RUN.py:221`. All other helper bytes remain identical. Independent AST inspection confirms that nested auth no longer assigns stage, while it still reads the outer actual source-staging receipt at `M/RED/RUN.py:207`. The outer receipt binding remains at `M/RED/RUN.py:175`. This directly addresses the preserved actual UnboundLocalError shown in `.claude/scratch/S96.1-F358-fullWIP13-RED-finalize-20261204.log:1`. No compiler/body outcome is inferred from that old preflight failure.

Reused the previous independent method assessment for unchanged generic14/8599, three-child BUILD/CAT/BODY, exact3 selectors, ordinary RED101/outer1 versus GREEN3PASS, source/config/ENV/tool guards, complete224 and six-role custody, and original-only same-role BUILD transitions. No helper argument, selection, source, work or error policy changes accompany the lexical rename. Future fields remain unready and no execution authority follows from parsing or manifest checks.

## Recovery and current binding assessment

`T/FINALIZE.py:63` now requires the fresh actual method-review path/hash and Root clean-review/full-read declaration. That review becomes the actual bound method report at `T/FINALIZE.py:82`. The old source report remains independently pinned. A stale clean method report is no longer hardcoded as the affected report.

Before creating a fresh epoch, `T/FINALIZE.py:71` requires the entire currently staged RED source through the existing whole source guard. The actual original staging receipt is rehashed and its Root/RED/variant/worker/qualification fields checked at `T/FINALIZE.py:72`. The preserved actual GREEN bytes must equal the frozen GREEN source at `T/FINALIZE.py:74`. The actual original receipt is1242 bytes SHA256 b796192512f6642de959e4b7294be04a12e249178d826986bca3cbeeaca4a373. It binds completed original RED staging and durable actual GREEN, not an invented compiler result.

The new RED path copies that durable GREEN into new evidence at `T/FINALIZE.py:144`, requires the original staging source22 whole and actual staged-text pin to match at line145, and does not write worker source. The only source-write statement is explicitly GREEN-only at `T/FINALIZE.py:155`. GREEN first requires actual RED postauth in the new packet and the preserved GREEN at `T/FINALIZE.py:148`. New staging metadata records RED recovery without source writing and links the real original receipt at `T/FINALIZE.py:159`. The complete selected source guard repeats before recording that proof at line157. The RUN staging validator at `M/RED/RUN.py:178` requires the genuine qualified variant/worker/source22 proof and does not falsely require a second RED write.

Fresh GLOBAL and same-F358 compiler seats still come independently from actual current state at `T/FINALIZE.py:80`. Current224 and all six actual role receipt/BODY bindings remain dynamically selected at lines85 and89. This supports a later real failed F387 compiler predecessor without substituting it for a successful executable role. No future session/wait/outcome or current role is hardcoded. Q2386 list/dictionary history handling and exact current Cargo-origin selection remain byte-applicable at `T/FINALIZE.py:104`, before the GREEN-only write. Foreign history remains provenance only.

Initial method seals are preserved in INITIAL-SEALED at `T/FINALIZE.py:78`. The actual new helper and full repeated preflight remain selected at `T/FINALIZE.py:161` and172. New finalization and delegated grant remain false at `T/FINALIZE.py:167` and170. The defect above concerns the later structured stop-output path, not these retained authority restrictions.

## Unchanged basis and limits

POSTAUTH is unchanged from independently assessed template2. Its actual wait/child-END, semantic marker and whole-case outcome checks, ordinary101/outer1 preservation, complete actual Cargo transition provenance, repeated source/config/role/224 guard and separate Root state projection retain that prior applicability. The relevant prior Q2386 affected report is `.claude/reviews/F-X358-fullWIP13-Root-Q2386-schema-pass2-20261204.md:1`. The original different independent Root-template review is `.claude/reviews/F-X358-fullWIP13-RED-GREEN-root-templates-pass1-20261204.md:1`. No new verdict is awarded on this reviewer's own unchanged original templates.

No actual RED/GREEN, compiler success, upper/client, HLD or whole provider acceptance is credited. Root's original7048/3e516b preflight remained before any child. The currently staged RED remains held. Root separately decides remediation, fresh fullread, source/receipt authentication, grant, execution, personal wait and postauth after an actual clean successor assessment.

Only this review file was written. No source/scratch/state/worker mutation, helper/template import or execution, ENV/tool/target/binary access, compiler/Cargo, formatter, runtime, process, network or held-tree operation occurred. Review ENDED.
