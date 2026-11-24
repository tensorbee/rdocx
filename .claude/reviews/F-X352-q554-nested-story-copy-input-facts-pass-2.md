# F-X352 Q554 nested-story copier corpus correction review pass 2

## Scope and independence

Independent assessment of Root's `.claude/scratch/F-X352-q554-nested-story-copy-input-facts-revision2-20261122`. I reported the predecessor's omitted comparison caller in pass 1 and authored adjacent operation-transport contracts. I did not author this successor. This pass reviews the three literal corrections, their direct source evidence and preservation, without reopening the complete comparison or ordinary-update graph.

## Assessment

Defects: 0. Smells: 0. Nitpicks: 0.

The revised `FACTS.md:7` explicitly bounds the counted production calls to field.rs and disclaims a complete Native-module caller census. `FACTS.md:49` likewise bounds the two nonrecursive invocations to that module. Their actual call sites remain `crates/rdocx/src/field.rs:6587` and `field.rs:6641`, under `import_fragment_content_with_state` at `field.rs:5843`, with recursion at `field.rs:8763`. These are the directly pinned ordinary images assessed in pass 1.

The added paragraph at successor `FACTS.md:51` accurately identifies `crates/rdocx/src/comparison.rs:1558` inside public `Document::compare_with_options` at `comparison.rs:1138`. The actual arguments are `&edited.package`, `&mut candidate`, `&source_part`, `&charts.part_map` and `&mut charts.copied`. The other invocation at `comparison.rs:27979` is inside the test declared at `comparison.rs:27960`. The paragraph expressly keeps this distinct entry outside ordinary-update reachability and input-role conclusions. This resolves the predecessor D1 corpus overstatement without granting comparison inputs to an ordinary operation.

Authenticated all seven successor members, seven original direct pins and six correction inputs, including the complete comparison.rs image and unchanged ended pass-1 report. Applying exactly the three EDITS replacements reconstructs the complete revised FACTS. Reversing them reconstructs the complete original FACTS. Both saved unified diffs regenerate exactly, and original PINS is byte-identical. Preserved original HND, FACTS, PINS and manifest hashes remain exact.

## Limits

The original failed packet and ended report remain immutable history. All other FACTS bytes are unchanged. This narrow correction does not independently recertify every unchanged statement, audit the wider comparison entry, establish complete transitive ordinary-update exclusion or provide new input eligibility, API, Source, runtime or provider readiness. No source was modified or executed in this review.
