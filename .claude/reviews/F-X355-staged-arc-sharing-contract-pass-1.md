# F355 staged Arc sharing, contract pass 1

Defects: 0. Smells: 0. Nitpicks: 1.

Disposition: the note supports a smaller, concrete one-site candidate and honestly retains its unperformed equivalence obligations. Correct the callable-name nitpick before treating the note as final. No source selection, implemented sharing, runtime equivalence, preallocation/funding proof, public API approval or B1/B2 closure follows. This is an independent contract audit of the new proposal, not a formal feature microscope or an independent reapproval of earlier notes.

## N1: name the actual revision mutation callable

`.claude/scratch/F-X355-current-design-20261120/STAGED-ARC-SHARING-PROPOSAL.md:54` calls the function Revision::owned_template_text_mut. The pinned source has no callable of that name. The actual function is Revision::template_text_mut at `crates/rdocx-oxml/src/revision.rs:930`, and its Arc::get_mut access is at939. Correct the method name while retaining the actual line citation and the distinction from accepted_run_segments_mut. This is a naming-only documentation correction. The described ownership behavior is supported by the actual source.

## Authentication and exact candidate

The complete proposal hashes to4688f9ed0386879d22ad8b59361833d40f7f87b40e0eb0f250813233a4897ccb. Independently authenticated every listed product, plan, progress and supporting-note pin, all matching direct canonical reads. Native remains6ba15d67, lower text77b779b1 and document3863ab1f. No private F358 source or held tree was inspected. The note is92lines with its candidate and scope at lines5 through13 and exact pins at80 through92.

Native serialize_in takes a slice of Arc body slots, and its loop retains item as the actual borrowed Arc. The existing new-block path emits that same item through its real ordinary or scoped producer before deep-cloning BodyContent at11759. Arc::clone(item) is therefore a concrete possible replacement that needs no reconstructed owner or new public carrier. The actual caller supplies the current body slice after resource validation. Direct callers still require the actual argument slot, rather than indexing frame.body.content. Evidence: `crates/rdocx/src/document.rs:11643`, `:11683`, `:11718`, `:11736`, `:11751`, `:11759`, `:31559` and `:31601`.

## Snapshot, uniqueness and lifetime boundaries

BodyBlockScan.staged is an immutable optional Arc. Its model loans retain that actual Arc, while the public loan Deref only borrows the selected paragraph. Cache hits still require real Weak upgrade, pointer identity and exact selector key. First qualification still parses bytes and compares finite supported properties and actual paragraph values. Sharing cannot replace any of those conditions. Evidence: `crates/rdocx/src/document.rs:9756`, `:9786`, `:9814`, `:9986`, `:9992`, `:10010` and `:10044`.

The existing COW mechanism is real. DocumentModel mutable dereference detaches the document. Paragraph/table target lookup detaches the selected body slot, and LazySlot mutable descent also uses make_mut. The uniqueness-sensitive LazyParagraph::install branch already replaces a shared direct paragraph slot without first cloning the discarded value. A newly retained staged owner can change which branch runs, so the note correctly requires an explicit contrast rather than claiming neutrality. Evidence: `crates/rdocx/src/document.rs:8382`, `:24059`, `:24395`, `:26269` and `:26321`, plus `crates/rdocx-oxml/src/document.rs:13805`.

Ordinary Field Clone carries no receipt producer, and shares source/span/ordered owners while copying its owned alternatives. Keeping the current body Arc instead postpones a possible deep copy until real COW. Existing source-map membership uses the actual source Arc, frozen Field membership records actual addresses, and prepared receipts require the live operation anchor. No new ingress or certificate is created by the proposed assignment. These ownership/address and inner-Arc differences still require the note's ordinary/scoped mutation and receipt contrasts. Evidence: `crates/rdocx-oxml/src/text.rs:2120`, `:2331`, `:2702`, `:3916`, `:4544` and `:6673`.

Weak proof lifetime can change without retaining a payload through the Weak cell itself. Current proof use remains pointer-bound, and equal-valued COW replacement requires another actual read. The cited lifetime control drops document, block and snapshots before expecting expiry. The note does not claim unchanged lifetime from equality alone. Evidence: `crates/rdocx/src/document.rs:100142` and `:100160`.

## Consumers, refusal and work scope

Independently searched BodyBlockScan.staged readers and producers. The inventory accounts for model classification/loans, context-piece sharing with reset proof locks, scoped correspondence, reuse alignment, masked frames and fresh read behavior. Production opened-paragraph facts do not lock or borrow a staged model through the test-only lending path. Other constructors, read-source-child round-trip producers and the namespace-clearing path remain distinct from the selected assignment. Evidence: `crates/rdocx/src/document.rs:9890`, `:10510`, `:10717`, `:11613`, `:11660`, `:12565`, `:12997`, `:13080`, `:13087`, `:31867` and `:38755`.

Field-token and unsupported-owner gates still require fresh actual parsing or decline reuse. The proposed one-site assignment remains after successful existing serialization/source copy and introduces no new fallible preflight, allowance or source membership. Assembly, retry and full fallback remain substantive. This supports candidate readiness only, not proof that all actual error, receipt, work and output contrasts will pass. Evidence: `crates/rdocx/src/document.rs:11662`, `:11718`, `:11753`, `:11775`, `:11798`, `:11800` and `:13087`.

No source evidence proves the complete new emitter bounds, byte/cache preallocation, later COW clone bounds or same-operation conservative/final funding. Removing this one unmetered ordinary clone does not recover Field allowance or establish a universal clone ledger. The proposal explicitly retains those obligations and its five contrast groups at lines66 through78. B1/B2 and the sole draft's Q378 boundaries remain hard.

No defects or smells are manufactured from the acknowledged future source/runtime work. Only this fresh report was written. No source, compiler, tests, controller, process, remote or cleanup action occurred. Review ends without remediation.
