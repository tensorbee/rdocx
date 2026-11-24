# F-X352 Q551 lower-parent bridges contract pass 2

Independent successor assessment of q524's Q551 remediation. Ruby authored the ended pass1 review. I authored adjacent storage, frontier and raw-owner material, not this bridge proposal or its correction. Those adjacent authored artifacts are not independently certified here.

Read HND first, full revised contract, original contract through the exact literal reconstruction, ended pass1, EDITS, both diffs, PROTECTION/PINS and needed ordinary factory definitions. Successor packet is `.claude/scratch/F-X352-q551-initial-related-lower-parent-bridges-contract-revision2-20261122`. CONTRACT is `642c6a6dcf0b2835720decec88f6db85652e6b5b13d5399655ac18e8e4af56ca`. All seven members authenticate under MANIFEST `cb5c523ed15e7409aec81faadce774cd52c34c24dd31219a3dd93c659a6d8e5f`. All eight direct pins authenticate. No predecessor membership recursion was performed.

## Findings

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

## Correction and actual callability

The ended D1 at `.claude/reviews/F-X352-q504-initial-related-lower-parent-bridges-contract-pass-1.md` identified that document-side operation gateways could not call the module-private complete notes factory, and that comments factory access was left implicit. Revised CONTRACT.md:75 explicitly declares pub(crate) CT_Footnotes::to_xml_root with four inputs including self and mandatory private parent. CONTRACT.md:84 explicitly declares pub(crate) CT_Comments::to_xml_with_parent with two inputs including self. The table at lines120 and123 agrees. The selected context type is crate-visible, while the document operation's identity/context loan remains private to its owner. No public context or factory is exported.

The exact current notes factory at `/private/tmp/s961-f352-model-acquisition-current1/crates/rdocx-oxml/src/footnotes.rs:208` is module-private and owns Writer/Vec creation, write_xml_root_in and the final W14 declaration Result. Its public footnotes/endnotes callers at lines199 and204 supply the actual root/item tags. The new note_tag operand names that existing item-tag role. The proposal adds the parent and narrow crate visibility to this complete algorithm rather than copying it into document.rs or bypassing the W14 tail.

The current comments factory at `.claude/scratch/F-X352-q504-notes-comments-storage-source-prep-20261122/prepared/crates/rdocx-oxml/src/comments.rs:176` validates first, then constructs Writer/Vec, calls write_xml_in and retains its W14 Result. The proposal moves this one substantive body into the explicit crate-private inherited factory, with public standalone coordination separate. No second validation or writer algorithm is required. Both complete factories borrow model/parent only synchronously and return owned bytes retaining neither loan. Their actual successful output guard remains in the operation gateway after the whole old Result succeeds.

## Exact preservation

Independently applied all four literal replacements to the complete21340-byte predecessor4c205774 and reconstructed the entire23260-byte successor642c6a6d. Reversing them recovers the complete predecessor exactly. Independently generated both directional diffs and matched them byte for byte. All four explicitly preserved predecessor member identities and the failed6829-byte review67cc9279 remain unchanged.

All six protected sections independently match their recorded bytes/hashes and remain identical: Scope/status, the three public operation gateways, reader family substitutions, Native mapping/seams, acceptance/error/lifetime and cost/API/controls. Every byte outside the four literal replacements is preserved. The correction is visibility/call-shape closure, not an implementation or runtime change.

The three proposed public operation bridges still use one existing operation, perform actual old admission or complete old writer work, and guard only otherwise-successful output. No Model acquisition, Source enrollment or nested capacity renewal occurs inside them. Old parser/admission/validation/W14 errors retain priority. The selected context still does not contain the removed resource_registry. Existing reader maps/cursors and Source checks retain their genuine provenance and withholding duties.

The real old work/parent pair direction remains intact. Ordinary workNone still reaches per-paragraph local work creation at its original private writer point. Supplied Source workSome remains supplied work. Replacing existing work operands by the substantive pair keeps the stated seven-input limits without an eighth argument, fake emission or substituted allowance. Full writer callers, distinct identity/work borrowing and descendant factory propagation remain actual source proof obligations rather than inferred compilation.

The standalone root providers, drawing/fragment/append joins, complete Source publication guards, production context/identity implementation, whole forest and accepting-root coverage remain explicit stops at CONTRACT.md:155,163 and171. The three public gateway signatures still require their normal API/HLD/SemVer qualification. This clean successor grants no source lease, available factory/provider, Source/Original authority, Body refusal, runtime or formal readiness.

No source/shared changes, Cargo, formatter, target, helper/script/controller/generator/process probes, unrelated optional definitions, withdrawn scan or held trees were used. Only this report was written. Review pass ends here.
