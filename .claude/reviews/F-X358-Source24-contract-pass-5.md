# F-X358 Source24 revision4.2 contract pass5

Independent contract assessment. Defects:1. Smells:0. Nitpicks:0.

## Read scope and identities

Read the latest revision4.2 handover7479B9b3852cc6735243f2395ce8bf4a961a576aab743babbfaa82134ff0a26516b77 and sole plan1728169Be0d86c55f7893ae2a032ab423df1c752e5c2273d9b5e2fa2e6a546fd376fde6f. Reviewed the operative source-role table alongside retained publication-coherence, three-caller and alias requirements. The active F358 author owns ongoing scaffolding. This review used the stable actual Source24 BEFORE images rather than treating that moving implementation as finished source.

Frozen lower text.rs is3030403B59e2da81adc2f8266caad75e9182185cdc59c07da096c7004e486f047d501d97 and document.rs is1793941B78b584dcfe26547fe16dd10bc143b2dcbca61ba5126fa6df78a50beb3b9d708e. Below, frozen text/document citations name .claude/scratch/F-X358-implementation-source24-20261202/BEFORE/crates/rdocx-oxml/src/text.rs and document.rs respectively. No source, plan, scratch, progress, helper, formatter, compiler, runtime or target change occurred.

## Defect D1, model-only Some registry is missing from ordinary eligibility

`.claude/plans/F-X358-design.md:9575` restricts its ordinary no-registry row to origins=None. The remaining Parsed rows at :9576 through :9578 assume a prior record, an eligible same-view transfer or missing required authority. At :9580 the final variant and actual prior record are declared the decision, while :9590 explicitly prohibits broadening the origins=None case. This leaves a concrete supported caller unclassified: origins=Some with a genuine prior Parsed Field that has no registry entry because this is an ordinary model-only operation, not loss of required original-source authority.

The actual first root is frozen text.rs:3232. rebuild_ruby_property_field creates WordOperationWork::model_field at :3235 and still passes Some(&work.field_origins) to handback at :3261. model_field at frozen text.rs:6592 delegates to model_fields, whose empty constructor creates an empty field_origins registry at :6609. register_model_fields at :6635 records current/source budget membership, not original source-map entries. Its recursive normalization children do not mint those entries. Consequently the Option being Some is not proof that the old retained Parsed objects possess, or were required to possess, mapped ingress authority.

This is not a hypothetical imported kind. The existing frozen test fx358_source6_ordered_install_rebuilds_current_metadata_and_keeps_markers at text.rs:73367 invokes the public set_cached_ruby_properties on both base and annotation variants of fx358_q392_parsed_ruby_parent. That fixture at :47154 has a real imported Complex MERGEFIELD child inside an owned Ruby under a parsed ordered outer Field. Its parse_paragraph at :55299 uses the ordinary CT_P::from_xml entry with no incoming map. The setter routes through actual ancestor rebuild at :3303. The same class can enter current Field normalization with model-only work. A new physical read can register its fresh Parsed view, but does not retroactively give the retained prior source an old matching entry.

Existing select_original_field_inputs at frozen text.rs:6711 only activates already attached physical/original facts. It does not populate a missing source entry. Generated readback via produced input remains initial_delivery=false at frozen document.rs:4513, and word_only at :1931 removes Original roles. Thus neither a successful output parse nor a cloned old raw allocation closes this omitted case.

Interpreting the table as all Parsed+Some require prior authority would refuse this existing ordinary setter family. Treating this Some-but-unregistered path as an implicit origins=None fallback would contradict the explicit table and leave the required-authority distinction undefined. Neither is a complete contract closure. This report identifies a missing required disposition, not an executed product failure.

Recommended bounded correction: explicitly classify the real model-only Some-registry case using its existing actual caller/admission and source-role obligations. Preserve the genuine prior Parsed source/raw/current state and absent registry disposition after complete same-publication coherence when that ordinary path never required old mapped authority. Do not pretend its actual origins operand is None, create an Original/ingress record, install the generated read map on the old raw source or exempt a genuinely required Parsed descendant. Conversely retain strict refusal when an actual existing mapped/projection requirement has lost its required old record. Specify the concrete existing operands that distinguish those routes, including a New parent with an ordinary Parsed child versus one whose prior mapped authority is required.

Add this real model-only setter/current-normalization case to the mandatory positives, including both rt/base and changed emitted views. Retain the required missing/expired/wrong-role/wrong-occurrence negatives and genuine eligible same-view transfer. A Some registry alone must not imply either original authority or universal refusal.

## Otherwise adequate distinctions

The source-role correction is otherwise justified. Frozen register_forwarded at text.rs:4097 calls register at :4160, which requires Parsed, exact retained raw length and matching correspondence for a live already bound source allocation. Preserving New as New and keeping prior retained Parsed maps separate from fresh emitted-view maps respects those checks. The actual old source Arc survives whole previous Ruby/Field cloning, so a genuine prior entry can remain selected directly rather than by value or registry-wide search.

register_occurrence at frozen text.rs:4056 mints incoming_record only from real initial delivery and genuinely Original pieces, and does not mint original facts for a fresh generated key. The proposal correctly preserves those rules, forbids generated-to-Original promotion and confines transfer to a genuine matching raw view. The alias ordering and actual canonical revision construction proof remain separate from numeric coherence rows. No smell or nitpick is established.

## Disposition

Close D1 before adopting the affected source-role portion. Unaffected implementation may continue under its existing lease. This pass grants no forwarding source change, actual positive result, LOCAL/provider completion or final acceptance. Only this review file was written. Defects:1. Smells:0. Nitpicks:0. END.
