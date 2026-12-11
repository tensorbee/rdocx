# F-X374, Source11 owner projection, applied pass 1

**Reviewed**: One test assertion in existing Native document.rs. One hunk replaces one line with four. Root codex authored this repair. This reviewer authored none of it.
**Verdict**: 0 defects, 0 smells, 0 nitpicks. Q1855 is closed at the source-premise level. Runtime qualification remains pending.

## Authentication and exact scope

Read Source11 HANDOVER first, complete owned and inverse diffs, both whole source images, failed Source10 cause review, canonical adopted Q1855 and current progress. Authenticated all18 packet members against manifest `e336a8dcb5901352f38d21565d6e2e0cef5910c0a5ce385c7c9bed5fda7f2b89` and every PINS entry. Actual complete document.AFTER.rs is5552756 bytes, `7c4a33153b20c9e915df18221692825f5fe5bef3803bbefd7f639bdb64d9bcda`.

Independently proved the entire afterimage equals the entire beforeimage with only the exact cardinality assertion replaced. Independently replayed both patches, verifying every context and removal line. The inverse recovers the complete Source10 document `bff1c4a0b1130aa436051eaefb79bd3d7aa10780e4d02b030ba4a6a3b8b579bf`. All remaining test bytes and all production bytes are unchanged.

Compared all7333 current tracked worker files and modes. Only upper document.rs differs from before. All7332 other tracked files,354 other source entries, source355 inventory, configuration30 and HLD5 authenticate. Field88 and the original regression are unchanged. Worker remains work/f-x374-codex at dd8df2fe28acc1286d916edd363aa2841e6f97f0. Current progress matches the sealed afterimage and preserves complete ACK/before prefixes. ACK names current226527-byte Root plan `6c7878d09c3d4845473891bfcae039805966672a64368ec40ba8e684b60a1301` separately from the retained historical worker plan.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

At F374 worker `crates/rdocx/src/document.rs:61732`, the replacement compares the exact ordered projected kinds Paragraph, Drawing and PreservedNode. It also proves cardinality through vector equality. This follows the ordinary source-defined fixture: one authored picture paragraph, its supported nested drawing and terminal default section properties. It does not learn the expected scalar3 from runtime or confuse projection with direct content. Both ContentLocation::item_kind and the existing public projection have the selected callable shapes.

The original locator is still taken from items[0], with the existing paragraph-kind assertion. The original body end and exact picture bytes/name/12pt by9pt remain. No paragraph, namespace, reopen, save, pre-gate getter, ordinal refresh or other fixture preparation was added. The actual clone/preparation and strict owner lookup still precede the baseline owner getter. Original full-byte/fingerprint/part/kind comparisons, public capture and genuine changed-owner negative remain exact.

The direct fragment boundary assertions remain `(0,1)` and `(1,1)`. Existing direct-content filtering excludes the nested Drawing and terminal body section properties, while end lies before that terminal section. There is no new expectation that three projected items are three fragment blocks, no production selector change and no weakened strict guard or source-proof policy. Every original exhaustion/atomicity regression assertion remains unchanged.

## Author validation interruption

Read the separately preserved AUTHOR-GUARD-INTERRUPTION and checked the actual pin representations. CONFIG30 uses SHA-string values while other maps can use full digest records. The documented postedit failure was a comparison of those different shapes. Independent checks of the correctly interpreted SHA values prove current configuration exact. Complete-source replacement/inverse and tracked inventories prove no second source or configuration edit is present in this successor. This is an authoring validation interruption, not compiler feedback, product behavior or a failed runtime assertion. Its exact record is retained rather than silently discarded. Static current state cannot independently witness historical wall-clock ordering beyond those preserved records.

## Qualification boundary

Actual failed Source10 finite3, manifest `65d68647ede4cfcc4e6d8edc000c84d2b5eac7c8312cd0a3caa96d51b7b9c165`, remains unchanged. Its BODY101 stopped at the old assertion before clone/preparation/strict owner checks. Source11 is uncompiled and unrun. Correcting that premise supplies no semantic PASS/RED or shipping stale cause. All previously unvisited owner/boundary/capture/negative/atomicity tails need actual execution. Q1851's compiler warning and full F374/LOCAL/final gates remain separate debt.

Only ordinary source and custody/review material was inspected. No Cargo, formatter, runtime, target, executable, environment query, private controller, process inspection, probe or held worktree was used. Only this review report was written. Review END and return to Root.
