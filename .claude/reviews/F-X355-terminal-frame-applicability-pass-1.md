# F355 terminal-frame applicability, pass 1

Defects: 0. Smells: 0. Nitpicks: 1.

Disposition: the terminal None arm is source-inapplicable within the stated successful current frame-producer domain. One supporting sentence needs an error-timing correction. This is neither global Rust unreachability nor zero-event runtime evidence. No defensive code deletion, fake-frame test, branch hook, test waiver, Source/resource or final acceptance is selected.

## N1: distinguish frame errors from later Source assembly errors

`.claude/scratch/F-X355-terminal-frame-applicability-20261121/FACTS-V2.md:17` says Source errors propagate before a successful frame is returned. Actual scoped Source assembly follows the successful frame return: `crates/rdocx/src/document.rs:11846` first obtains head/tail, and compose_sources, root declaration, repeat_source and finish_source can then fail at :11861-11864. Those failures propagate as Err from assemble_in. They do not undo the successful frame producer or return either None.

Describe model/root/body-frame writer errors as preceding successful frame return, and scoped composition/declaration/copy errors as later Err propagation from assembly. The distinction does not change the bounded inapplicability conclusion, but preserves the actual error ordering rather than suggesting all Source demand precedes frame production. This is a factual wording nit, not a demonstrated product defect or funding result.

## Authentication and exact source basis

Confirmed this fresh report absent and git-untracked. Read the complete HANDOVER, original/current facts, citation correction and pinned canonical sources. Authenticated the original three members against manifest94d9be497fce6eb15d0d36d392e3900fc5fb879a19dcc88eae8166415d15bd77 and both supplemental members against manifest1c8b93aed298cbc81f109b678cbb7b5a92a4a2ece779bb8668f7c0663e3fe8c4. Every PINS entry matches its complete actual file hash and length.

FACTS-V2 differs from the preserved original only by the three disclosed adjacent citation substitutions11784 to11777,11804 to11797 and11805 to11798. Canonical Native is6ba15d67, lower document3863ab1f and actual private Candidate232f281f. The latter retains the independently reviewed production contrast only at Native11759. No source was modified or source epoch substituted by this review.

## Successful head producer

Native root_start_tag at `crates/rdocx/src/document.rs:10884-10889` requires a ?> pair and some later > byte. Its returned range is a lexical coordinate, not a complete namespace or well-formedness proof. The current producer guarantees enough bytes for Some without needing either stronger assertion.

Lower `crates/rdocx-oxml/src/document.rs:14618-14621` obtains body_frame_xml through write_part(Frame) and rejects absent tail as Err. write_part constructs a new empty Vec writer and calls write_part_contents with fallible propagation at :14542-14558. Only after success does it split at the actual recorded mark at :14563-14570. Missing marking and earlier writer errors do not produce a successful arbitrary head.

write_part_contents validates the model and root scope before emission, then writes the fixed XML declaration and document start at :14590-14597. Background bytes follow those emitted bytes. CT_Body::write_marked validates the body, writes its real body start and calls mark at :14100-14102. Frame mode omits body children at :14104. Consequently the head split is after the declaration/document/body starts, and neither selected child nor arbitrary kept/scoped input can supply a replacement head. A later section or end write failure still prevents successful write_part completion.

Thus the actual successful head contains ?> followed by > before its marked boundary, satisfying root_start_tag. This does not claim that arbitrary helper inputs have that property, that malformed retained data is newly admitted, or that a conditional w14/frame-read proof is the same operation as this lexical range lookup.

## The two None causes and real retry

Inspected all assemble_in control flow at Native11839-11938. The only None returns are failed root_start_tag at :11848 and nonempty mismatching kept_root at :11890-11891. Scoped or ordinary assembly errors use Err, while later optional frame/proof unavailability does not return serializer None. The first None cause is unavailable after the successful head producer just established.

serialize_in passes kept_root through reused.then_some at Native11777. The second None cause therefore requires actual reuse. That result reaches the guarded recursive retry at :11797 with kept=None. In that recursive call there are no reusable old blocks and no supplied kept-root argument. Its successful frame has the same Some invariant, so neither None cause is available there. A failed recursive producer propagates its actual Err rather than reaching a success fallback.

The terminal None arm at :11798 requires None without reuse. It has no applicable cause within this exact current producer chain. Empty content, optional kept-frame proof and unsupported cache/read reuse do not introduce another None producer. The conclusion is domain-specific and depends on preserving these actual callers/producers. A future alternate head producer or changed None condition would require a fresh applicability assessment.

## Existing observations and retained obligations

The actual A1 changed-root qualifier exercises the real kept-root mismatch/retry, with serialized_children1 and complete byte/property/reopen observations. Its Before/Candidate results do not report terminal no-reuse None or frame.to_xml fallback. Evidence: `.claude/reviews/F-X355-staged-arc-frontier-runtime-pass-1.md:17-23`. Q400's actual three-row lifetime contrast remains separate at `.claude/reviews/F-X355-q400-nested-runtime-pass-1.md:1`. Neither becomes a new execution or a count of zero terminal events through this static argument.

Existing model/root/Source/resource/write refusal and atomicity controls remain necessary at their reached sites, including real retry demand with no refund. Ordinary/scoped copy charges, allocation/frame/cache bounds, related/read fallback domains, B1/B2 and all formal/final gates are unchanged. Original25 controls keep their named producer/artifact epochs. No artificial positive should replace this source-domain reasoning, and the defensive arm should remain present.

Only this fresh report was written. No source edit, compiler, test execution, process probe or remote action occurred. Review ends here.
