# F-X352 package Word-part held-storage facts, pass 1

Independent finite source-facts assessment of q524's packet. The reviewer authored adjacent Native held-input/caller facts and the separately reviewed comments proposal, and assessed typed notes. The reviewer did not author these package payload/alias facts. Those adjacent contracts are not independently recertified here, and no complete Native forest or API is selected by this review.

## Authentication

Read HND first, complete FACTS, PINS and the six explicitly named ordinary Rust inputs. All six input byte lengths/full hashes authenticate. Both declared output hashes authenticate. FACTS is e1f733700ef8eb7c45ec6db51d6a1748de2bfa4221f46b7e98ed6ae8f8c964eb. PINS is16fae03f7baa5402305699702db1acc81c5219fc598f9fb754479e3dec1fbc6e. No predecessor manifest was recursively authenticated. The packet makes no runtime claim for the separate Document component, and this pass does not assess actual123.

OP denotes /private/tmp/s961-f352-model-acquisition-current1/crates/oxml-opc/src/package.rs, hashef62a59206f09973ff89dfce86666042122eaafe360811ee99153a62cee6df47. ND denotes that root's crates/rdocx/src/document.rs, hash6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87. NF denotes that root's crates/rdocx/src/field.rs, hash958aff38fea1e45b471040595ab651126b5c42d4f57d03f225063f21bba68f76. LD denotes .claude/scratch/F-X352-q539-model-acquisition-cfgtest-source-prep-20261122/prepared/crates/rdocx-oxml/src/document.rs, hashd98fed5264ac6cbddec2acd952b4fd6da16e62bb72d931db1a8bb019427d6967. LT denotes .claude/scratch/F-X352-q504-causal-index-source-prep-20261121/prepared/crates/rdocx-oxml/src/text.rs, hash25880bab318a1c475c12d464c8f934be783fc331aaa5ae6d5fa7c6908461485f. LTA denotes .claude/scratch/F-X352-q504-prepared-control-reader-fixture-source-prep-20261122/before/crates/rdocx-oxml/src/text.rs, hash59ef90775578116a173e39f9b54a5be7f11436232a69711fcab0b5ef5700fcc5. OP:1181 and equivalent citations below identify those exact paths and lines.

Output was absent and untracked before writing. Only specifically pinned ordinary Rust and packet Markdown/JSON were read. No source/shared file, Cargo/formatter, target, binary execution, script/controller/generator, process/probe or held tree was used or changed.

## Defects

0.

## Smells

0.

## Nitpicks

0.

## Actual package storage, access and copying

OP:242 stores parts in HashMap<String,Arc<Vec<u8>>>. The ordinary reader at OP:759 normalizes names and moves each decompressed Vec into a new Arc at OP:772 before insertion. It does not content-intern equal payloads. OP:350 clones the map/Arc handles. OP:1197 accepts owned or already shared data and replaces the candidate map entry with data.into. This permits genuine caller-supplied Arc sharing but does not prove aliasing between arbitrary equal parts or distinct names.

get_part at OP:1175 and get_part_shared at OP:1181 use the same deterministic actual-key lookup. The first lends the stored Vec's slice, the second lends its actual owning Arc. The shared accessor does not clone the Arc, allocate another payload or decide Word eligibility. ND:27842 clones the staged package/main-model handles. Its original receiver retains the entry payloads while the candidate replaces its own map entries. A borrow from that original package has a real lifetime anchor, with the required end before mutable receiver commit. This is storage/lifetime feasibility, not an initialized owner.

The field-story return values really are copied. NF:1004 returns owned story Vecs. Header/footer discovery at NF:19541 uses current section/reference selection, matching internal relationships, resolved targets and deduplication before get_part(...).to_vec at NF:19589. NF:19610 applies the requested relationship type/internal condition and copies selected note/comment part bytes at NF:19628. include_comments and include_control_sections remain real distinct caller policy. No glossary/arbitrary-part inclusion follows from these helpers.

Those copied Vecs are not the original package Arc. Later physical paragraph construction at NF:19885/NF:19899 and post-flush candidate parts likewise cannot acquire original identity from equal bytes or their representation type. ND:32797's ordinary dirty flush may replace note/comment parts before candidate field discovery. The facts preserve that distinction and do not demand that all selected later candidate buffers already existed at entry.

## Existing allocation identity primitive

LD:35236 observe_shared_xml accepts precisely &Arc<Vec<u8>>. It keys Arc::as_ptr, checks actual payload-length addition, reserves membership fallibly before insertion, and commits only afterward. Repeated actual Arc allocation contributes once. A different Arc allocation with equal bytes remains a distinct shared-storage operand. No XML/namespace parser, name-based identity or content hash supplies that key.

The same standard-library operand type can therefore describe a genuinely selected package payload without passing OpcPackage into the lower crate or adding a new dependency edge. This does not make the helper publicly callable: its acquisition type/method are crate-private cfg(test), and LD:35121's root enum has no raw package-part variant. The facts correctly retain that concrete entry/production-provider stop. The shared-allocation set is distinct from observe_owned's owner/slot/index/part identity, so the proposal does not authorize deduplicating unrelated owned Strings or raw slots by contents.

## Genuine retained aliases and non-alias bounds

The named retained aliases have real producers. ND:8574 Parsed::of clones its package at ND:8584, while current package replacement can leave those opening parts historical. LocalCellSource at ND:8161 stores an Arc. Its conditional classified producer at ND:8179 obtains the actual package slice and locates its backing using pointer identity before Arc::clone at ND:8191. That is a real conditional alias, not a universal cache available for field-bearing inputs or byte-equality authority. StylesPartCache at ND:8144 stores an Arc beside a typed model, and ND:30142-30178 obtains get_part_shared and clones that exact Arc. Styles/source-cache eligibility remains excluded from the selected Word-story claim.

OrderedFieldResult instead owns normalized_xml:Arc<Vec<u8>> at LT:2398. The simple producer at LT:11864 creates Arc::new(raw[result_bounds].to_vec()). Deferred complex completion at LT:14714 and LT:14734 constructs another normalized Vec/Arc. The existing typed acquisition observer LTA:51963 consumes that actual normalized Arc. FieldSource::Parsed at LT:9122 holds a different owned raw Vec inside Arc<FieldSource>. Native's ordinary CT_Document::from_xml(doc_xml) at ND:30123 lends a slice, not a package Arc transfer. These producer/type facts support the finite no-established-package-alias statement. Field/model clones may share their normalized result Arc without sharing the package's whole-part allocation.

The packet does not turn this bounded producer inventory into universal non-aliasing for every possible private/future constructor. It neither fabricates a direct package-to-Field alias nor suppresses actual independently owned storage because bytes occur inside or equal a package part. Other generated/copy cache Arcs remain unclassified rather than assumed original inputs.

## Scope and remaining proof

The facts establish a concrete existing held-buffer loan and compatible private allocation-identity primitive. They do not choose which actual current Word targets, typed dirty models, namespace/relationship context or historical caches belong to the whole original MODEL forest. Existing missing-target, internal/external, section and include_comments behavior must remain with their actual selectors. No scalar, namespace-binding validity, new root, Original fact, Source role, public API, initializer, parent/finalizer, numeric capacity or provider readiness follows merely from Arc storage.

No raw-root implementation, fixture, binary/runtime, complete Native forest, formal/global policy or acceptance claim is supplied. The limitations in HND/FACTS are consistent with the actual source. The review pass ends here.
