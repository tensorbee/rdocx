# F-X352 glossary storage contract pass 1

Independent contract assessment of Ruby's glossary component. I authored adjacent numeric provenance, namespace storage and notes/comments source artifacts, not this glossary proposal. Those adjacent artifacts are not independently certified here.

Read HND, the complete CONTRACT, PINS and MANIFEST in `.claude/scratch/F-X352-q504-glossary-storage-contract-20261122` and the directly relevant ordinary Rust sources. CONTRACT SHA-256 is `c4823a536c304c126b0fe82ba238b9d3cb3bf08714e7eed52d8313b0f1677cf3`. MANIFEST SHA-256 is `cf8aa7b9cfddbc1609aff5d2243e06aae0a58984e0a3513cf683a89b1df91836`. All three members and seven direct ordinary input pins authenticate. Mutable plan/progress observations have advanced and remain historical context. No predecessor manifest recursion, scripts, helper/controller/generator/process evidence, held trees, live source changes or execution was used.

G below means the pinned `/private/tmp/s961-f352-model-acquisition-current1/crates/rdocx-oxml/src/glossary.rs`. D means the pinned immutable ff6d7d35 document kernel from the notes/comments source packet.

## Findings

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

## Assessment

The disposition table at CONTRACT.md:17 covers every field of the three public held models and both private companions at G118 through G178. Root raw, entry raw, body wrapper, prefix Strings, inherited namespace map and property-source buffers are separately owned selected storage. Ranges, flags, semantic properties and the eight-field semantic snapshot are excluded. No hidden shared wrapper payload is invented. The private Box remains observable only within its existing glossary module under the actual properties owner.

Both current Body and original_body are genuine stored successors. G1088 constructs the snapshot through the actual Body clone, while G670 validates current then original Body. D13648 and D13662 show distinct owned Body metadata with shared Arc<BodyContent> descendants. The proposed traversal therefore counts independently owned slots in each actual Body and deduplicates only genuine shared children through the existing kernel. Equality, unchanged state or root Arc aliasing cannot substitute for those ownership facts.

The three borrowed nodes and kinds at CONTRACT.md:63 use concrete existing types and actual value addresses. Five disjoint slot tags at CONTRACT.md:73 distinguish root wrappers, indexed modeled properties, prefix storage, output prefix and inherited bindings. Existing RawXml, SourceXml and positioned ExtraXml slots suffice for the remaining records. The three substantive three-input observers remain in existing glossary.rs with legal access to private source fields. They borrow existing values without copying a map, exposing a private source type, introducing an accessor or changing WordOwner admission. The explicit entry queue order at CONTRACT.md:97 processes properties, current Body, then original Body. Checked growth, owner completion and whole-Err result behavior remain the existing kernel's work.

Actual constructors support the proposed premises. G372 builds the authored entry wrapper and parses it, clearing only source_span. G540 captures a separate owned entry and G544 clones actual inherited namespace context. G1082 permits missing properties through the existing sourceNone constructor path. G1102 retains the whole properties record, root companions, indexed field XML, positioned opaque XML, context and output prefix. Empty property input expands only its separately retained start/end companions at G1169. Namespace context at numbering.rs629 and658 includes both encoded binding and bare Word alias, giving the stated64 bytes for the canonical w binding. Acquisition does not reconstruct or normalize that context.

Independent literal-width checks confirm W60, authored entry139, empty glossary137, parsed entry68, raw child22, rich properties68 and modeled name record19. The prospective sums follow those fixed operands: authored entry340, properties106, authored root477 and no-shared clone954, parsed root541 and clone1082, raw-child entry406, shared-child clone union790, separately constructed equal entries812, and rich properties201 with clone402. Semantic-only sourceNone properties contribute0. Expected totals do not come from product serialization or a preceding acquisition result.

The fixtures retain meaningful public producer and identity gates at CONTRACT.md:105 through CONTRACT.md:147. They require exact raw/context spelling, source presence or absence, actual current/snapshot Body shape, real Arc aliasing or separation and independent owned clone addresses before acquisition counts. The raw-child constructor is not presumed to retain the guessed spelling silently. A failed setup must stop without repinning the total. Public semantic edits do not remove retained source storage, and scalar padding cannot add capacity.

Old admission and writer Results remain outside acquisition. Module-local observer borrowing, metadata costs and checked failures are explicit at CONTRACT.md:151 through CONTRACT.md:155. The immutable ff6d comparison is not treated as a moving candidate or a glossary runtime. No actual source candidate, type check, fixture execution, complete Native forest, production initializer/provider, Source/Original authority, Body reservation/refusal or formal readiness is granted. Separate source selection, independent changed-source assessment and actual qualification remain required. Review pass ends here.
