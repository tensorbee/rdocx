# F387 lower A WIP9 Comment and PI affected source pass 3

Verdict: 0 defects, 0 smells, 0 nitpicks in the affected repair and additive control. This is a source assessment, not full A acceptance or a compiler or body result. Review lease ENDED with this report.

## Scope and evidence

Read the checkpoint HANDOVER first and assessed the frozen WIP9 source against its exact phase before image and the previous WIP8 affected review. The checkpoint is `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/Q2326-LOWER-A-IMPLEMENTATION1-20261204/CHECKPOINT-LOWER-A-WIP9-20261204`. Below, `SOURCE` means that checkpoint's `SOURCE/crates/rdocx-oxml/src/text.rs`, and `PHASE` means its sibling `Q2359-COMMENT-PI-SOURCE1-20261204` packet.

Independently authenticated all 39 manifest members, all 16 current source snapshots, and the predecessor's 16 snapshots. Only text.rs differs between the two source dictionaries. The exact phase forward patch reconstructs AFTER from BEFORE in memory, the inverse reconstructs BEFORE, and AFTER equals the checkpoint source. The authenticated dictionaries retain 7109 tracked entries, 355 source entries and modes, config30, HLD5, and the raw and NUL index records. This authenticates the supplied frozen evidence, without asserting a fresh moving-tree or runtime qualification. The complete A baseline proof remains separately recorded in WHOLE16-INVERSE-PROOF.json.

Manifest: 5563 bytes, SHA256 `26a97600fddb800227fdba1c3b10f22e8e8b04db04d01345308840f5d0aa7e26`.

Frozen text.rs: 3051013 bytes, SHA256 `90643ad7884f6e5bd9d71fd836d09140b9252db6713bb4c496440bc81887daab`.

HANDOVER: 4672 bytes, SHA256 `d5f6725485f98af23db3205c29d6d76462747484c18c70d4fa6218369b32fa57`.

## Changed mechanisms

At SOURCE:18515, the existing run reader now records the actual Comment or PI range through context_raw when the real run opening and actual event start are available. The original capture_standalone_event, extra_xml insertion and modeled-child position remain in their original order. The actual run opening is acquired by the existing constructor at SOURCE:18188. The existing context_raw at SOURCE:4086 checks the retained context and source mapping before appending its Raw observation. The repair introduces no extra reader, getter, parser, favorable source fallback or model mutation.

At SOURCE:22187, the Complex source walk records Comment and PI windows from the same reader's before and after positions in its existing raw_children collection, only when source collection is active. It then continues without advancing modeled boundaries. This preserves the event's real ordinal and ordering, including adjacent events with the same modeled-child position. The existing matching at SOURCE:22248 still requires the source windows to agree with the retained run raw slots, and still removes unavailable source evidence rather than inventing a match. The caller at SOURCE:23970 supplies the actual producer/run context. The ordinary nonpublication route remains outside this source-window collection.

These changes address the two independent loss seats identified in the actual failed diagnostic: the run observer discarded context, while the Complex walk omitted events that the original run model retained. The repair does not change the original typed model, XML retention, read/error order, marker matching or original callback count. Existing source mapping and observation work remains on the real producer path. The phase patch contains no temporary diagnostic output.

## Control and preservation

The complete new body at SOURCE:70785 exercises Comment-only, PI-only and adjacent Comment/PI fixtures inside an actual Complex result, with before and after events in the same physical run. It requires ordinary/observed document equality, the real retained protected observation, scalar result positions `(0, 0)` and `(0, 1)`, exact selected-event occurrence counts, exclusion of the surrounding events, and a valid work ledger. It does not substitute an optional assertion for the required observation or derive its expected membership from the returned source windows.

Removing only the additive test restores the entire prior tests module byte for byte. Independently reproduced the declared 1271661-byte slice beginning with the newline immediately before `mod tests {` and extending through EOF, SHA256 `21cea54c8b22e7e51f73bbdb75cdcb0c0535b3d2d8353019ac4db80380fa0956`. The preceding cfg attribute is excluded from that declared slice. Including that unchanged attribute also restores an exact 1271673-byte slice, SHA256 `c722afcc74f26822495b96c2ac5f79055974ded1ec7a16c1f5f5535fd9bc7e65`. Thus every original complete body and assertion is preserved, rather than merely retaining selector names. The unaffected WIP8 assessment is reused only for source members and mechanisms shown unchanged.

## Findings and limits

Defects: 0.

Smells: 0.

Nitpicks: 0.

All 18 repaired normal bodies are UNRUN in this source assessment. The previous temporary diagnostic BODY101 is failure evidence, not ordinary-source acceptance. The existing complete Complex body must actually reach its previously unvisited Simple-child tail, and the new control must genuinely run. The separate failed-prefix proposal, including its outside-A16 mechanical caller migration, is not applied by this checkpoint. Full A, Native B, remaining source/work/lifecycle/caller controls, clients, API and HLD reconciliation and final provider gates remain pending as explicitly stated at HANDOVER.md:15 and HANDOVER.md:25. Root owns fresh source, environment, artifact and execution qualification. No runtime or remediation was performed in this review.
