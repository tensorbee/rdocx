# F-X358 Source24 checkpoint7 applied pass 1

Independent audit of the checkpoint6 to checkpoint7 increment. Defects: 3. Smells: 0. Nitpicks: 0. I did not author the implementation, its tests or its controller. No source fix or runtime was performed in this pass.

## Evidence and scope

Read the complete checkpoint7 HANDOVER, 8327 bytes, SHA256 f485e8f6d6a5b0e8ecd63cc64bf1c4e7dd94ceb4e7d6d54f987e671aea8c0096. Authenticated all 38 members of its actual top-level-array manifest, SHA256 437657c40fd917b362ad957a8aa14122e3f9969d4956304aba2d68fb05955a78. Applied both incremental patches in memory and confirmed exact reconstruction of all five changed source files in both directions. No source file was written during that check.

The frozen worker is work/f-x358-codex at HEAD/Base11b52ba62cc2a321667e669f3afc8729e813ef3a. Current text.rs is 3217642 bytes, SHA256 f4d14896935b8556e138eaeac9e4ddcaca59a5ed37584eadf01226a96fbe3f31. Progress is 126665 bytes, SHA256 cf8099fa23d3aaa690f687797a21dd3137b1f21c9c7d9e4e7670e72bbb5837ae. The approved canonical read epoch is 1855133 bytes, SHA256 adb70a4ca1e4030ee0a8309c63c2265112b50f02cdb8ba20edb58cb46f43ed0a. Source citations below name files in this frozen worker. The corresponding immutable copies are under .claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT7/SOURCE/.

Read the actual ended checkpoint7 build receipts without operating Root's session. Root68363 was personally waited by Root through8751c5, outer1. Its one build child returned101 and all boundary guards qualified. The five compiler diagnostics below are actual E0616 results in BUILD-COHORT.stdout. CAT and BODY were not reached. There is no selected or copied artifact and no behavioral pass or semantic RED from this attempt. Root's owner receipt reports the lane RELEASED. This audit did not launch or wait any compiler or test.

## D1. The new cross-module work updates cannot access their selected counters

The new constructor map and its actual push seats access range_visits at crates/rdocx-oxml/src/content_control.rs:3603, :3676, :3687 and :3707, and row_capacity_bytes at :3610. Both fields remain module-private at crates/rdocx-oxml/src/text.rs:6515 and :6516. RubyPublicationWork::add being crate-private does not make the fields named inside its caller's closure accessible. The actual build reports E0616 at all five sites and prevents every selected body from executing.

Make only these two existing unit fields crate-private, preserving their checked add use and the current constructor code. RubyPublicationWork itself is already crate-private at text.rs:6513 and its other shared work fields already have that same visibility. This creates no public API and is narrower than adding forwarding wrappers solely to select individual fields. No additional unit or counter meaning is needed. Recompile the actual current lower artifact before cataloguing or running the eight bodies.

## D2. The new stored publication copy omits its initialized metadata payload

The implemented stored-row copier reserves destination rows and charges capacity and visits at crates/rdocx-oxml/src/text.rs:6758 through :6761. Its copy_for_publication then copies the path at :6772, property occurrences at :6783, token entries at :6807 and run records at :6809. These paths charge capacity, path entries, visits and text payload, but never publication_payload_bytes for the initialized copied numeric publication vectors. A nonempty stored sidecar can therefore add actual publication metadata copies while reporting zero initialized publication metadata payload.

This is a gap in an implemented copy, not the disclosed unfinished retrieval. The selected live registrations pass actual publication.values at text.rs:3323 and :11120. The operative plan requires actual copied metadata payload at .claude/plans/F-X358-design.md:9840, and gives initialized concrete vector bytes a distinct publication_payload_bytes meaning at :9973. The existing publication_vector implementation at text.rs:6619 already keeps that quantity separate from destination capacity and token string bytes.

Account the actual initialized row, path, run, property-occurrence and token-entry copies with their real private element sizes at the executing copy seats. Preserve the separate existing token string payload and actual destination capacities. Replace overlapping bookkeeping rather than counting a vector visit or backing allocation twice. Do not repair this by cloning again to measure, walking a second copy, or treating copied Vec headers as another backing allocation. Retain exact reached prefixes if a later optional reservation fails. An existing-module control should distinguish initialized payload, spare source capacity, actual destination capacity, and a zero-length copy, without fabricating Source or a forced allocator failure.

## D3. Repeated stored-sidecar consistency comparison performs an unmetered recursive walk

The new repeated-registration branch compares previous != rows at crates/rdocx-oxml/src/text.rs:4196 without any update to the supplied RubyPublicationWork on that path. The newly derived equality at text.rs:6291 descends path and run vectors, with run equality added at :6266 descending property occurrences and token entries, including owned text values. Thus an equal nonempty repeated registration can inspect all of that metadata while retaining exactly the incoming work counters. A mismatch can likewise inspect a substantial prefix and only set invalid.

Keep the same live allocation and old map/result checks. Perform the necessary plain-metadata consistency comparison with reached visit/path work at the actual comparison operations, preserving short-circuit behavior and sticky mismatch. Do not add a second accounting traversal after derived equality, a clone, a model/source lookup or a fresh XML comparison. If repeated Some registration is unnecessary for the selected complete contract, remove that added optional consistency path rather than presenting an unmetered walk as measured work. In either case preserve the old None registration behavior and actual source allocation association. Add a focused existing-module control for a genuine same-allocation second Some registration, equal rows and a late metadata mismatch, asserting unchanged old Result and retained reached metadata work. This is source inspection of the implemented private branch, not a claimed executed public failure.

## Other reviewed boundaries

The Q2155 change at text.rs:6619 counts the vector and initialized elements with checked arithmetic and retains the separate payload, capacity and handle units. Its new zero/one/many and merge/overflow expectations match those meanings. No second payload walk was introduced there.

The two Empty model constructors remain distinct. The manual SDT Empty branch at content_control.rs:3414 still constructs its old empty CT_R, while the ordinary CT_R constructor retains its own synthetic root records. The shared factual method at text.rs:22897 records only the actual Empty extent and actual raw-slot count. The attributed fixture checks model parity and the intentional difference from ordinary CT_R attributes.

The inline input constructor map is filled at actual Run, Control and Revision pushes. Its physical-root replacements are saved by canonical slot at text.rs:22443 and restored outside the old Result closure at :22515. Final logical mapping runs only after the old exhausted-iterator check at content_control.rs:3719. The new SDT fixture's literal topology independently supports physical direct-run indices2 through6 and8 through12, versus final logical Field indices2 and4. Its nested control occupies physical path[1,0], independently of those direct runs. No model equality or equal-XML lookup supplies the mapping.

The ordered postorder transfer retains the actual moved Field and pending rows together, using constructor positions rather than Field receiver addresses. The three-level fixture's begin groups start at original run indices0,3,6, matching the authored first_run expectations. Removing the obsolete Field-address gate follows operative revision4.1 and leaves the actual writer-target checks intact.

The five-file increment keeps the named ordinary body/table/placeholder caller dispositions None. The selected paragraph, recursive SDT and existing revision routes use independent bags. Old failure paths hand back reached work while discarding unsuccessful local candidates. No additional semantic or topology defect was established in those inspected paths.

## Smells

0.

## Nitpicks

0.

## Limits

This is an increment audit, not a full Source24 microscope or provider completion. The disclosed paired Simple branches, wider Some ancestors, crop and parent-shell assembly, stored-sidecar retrieval, final physical/logical pairing, genuine prior source/fact holds, strict complete current/source predicate and alias handback remain unfinished. Their declared incompleteness is not counted as a defect in this pass. All eight selected bodies and all twenty-one Source24 bodies remain unrun at this checkpoint epoch because the actual build failed. No hash, installed, resource, external oracle or final union gate was performed. Only this review file was written. END.
