# F-X395 toggle Cow and resolver correction, pass 1

Verdict: 0 defects, 0 smells and 0 nitpicks. This is an affected source assessment of Q1008/Q1009, not a successful compilation, runtime result or full-feature microscope.

Read HANDOVER first and authenticated all12 ordinary members of active395 `F-X395-Q1008-Q1009-compile-repair-source1-20261125`, manifest `736871691c3b79c7dc503b8026daa9b5e48a1d9b2f270abc14de6fcdcd0cee80`. Read the complete three-file before/fixed images and their deltas. Independently regenerated exact forward/inverse hunks from the images, including the inverse's file-role headers. The inverse reconstructs all three complete before-images. Verified all25 live source pins remain exact against FROZEN-SOURCE25.json. The unapplied candidate changes no other file.

Fixed candidate PPr is6efd317c, RPr17739ac2 and text93bc7222. Source citations below refer to the immutable packet fixed images. The recorded failed CHECK ecf72d51 remains CHECK101 with no LIB, catalogue or body credit. This review did not rerun it.

## Q1008

At `crates/rdocx-oxml/src/paragraph_properties.rs:2481-2518` and `crates/rdocx-oxml/src/run_properties.rs:3082-3119`, the two scoped retained-toggle adapters now pass the actual Cow name/value strings as_ref to the existing push_attribute_value. Attributes are encoded once into a temporary BytesStart, then extracted as owned lexical String pairs for the existing seven-argument write_word_toggle. The temporary element supplies attribute encoding only. It is not a namespace owner, emitted record or source-authority surrogate.

The encoder at packet `crates/rdocx-oxml/src/text.rs:5492-5500` distinguishes namespace declaration values from ordinary attribute values. Its ordinary attribute path retains the established character references for tab, LF and CR at :5451-5453 and :5478. Merely borrowing a Cow and applying generic escape would not provide that normalization-sensitive behavior. The correction uses the same substantive encoder as the established attribute publisher rather than inventing a second escaping rule.

Actual boolean selection, local element name, current namespace operand, role, emission, root lifetime and retained-attribute order are unchanged. Lexical names and prepared values become owned before the temporary start drops. No new trait, generic, helper, API, input decode, model mutation or conditional selection is added. Existing Source/no-frame branches remain exact because both replacement spans are inside the unchanged scoped-publication branch.

## Q1009

The five new test resolver calls now go through the current NsReader's resolver. The only changes in packet `crates/rdocx-oxml/src/text.rs:54677-54703,54798,54877,54994` are receiver qualification and necessary line wrapping. Input fixtures, live namespace state, expected namespace URI/value, multiplicity and every assertion remain unchanged. No namespace is supplied or synthesized by the correction.

Checked the pinned local quick-xml0.41.0 source. `src/reader/ns_reader.rs:121-124` exposes resolver by shared reference to the reader's actual namespace resolver. `src/name.rs:870-880` supplies resolve_element and resolve_attribute on that resolver, with the latter explicitly excluding the default namespace for unprefixed attributes. Thus these are the actual existing callable methods for the tests' intended observations. No dependency installation, network access or alternate library version was used.

## Limits

No new finding is established. My previously disclosed F397 donor authorship is unchanged. I authored no F395 product repair and did not independently re-review my donor behavior here. The unchanged broader source is covered separately by the ongoing full microscope, not newly certified by this bounded pass.

Candidate application, actual CHECK/LIB/catalogue/body qualification, all proposed namespace/retained-attribute controls, mutants, scoped gates and final union/Native/Word/schema/hash49/CI/SemVer obligations remain pending. Correct source-level typing and callable placement do not assert actual compilation. Only this canonical report was written. No product, plan, test, progress or status changed. No Cargo, executable, runtime, process inquiry, network action or cleanup occurred. End of this affected pass.
