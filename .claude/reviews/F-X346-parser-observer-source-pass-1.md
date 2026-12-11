# F346 parser observer source pass 1

Defects: 1. Smells: 0. Nitpicks: 0.

## Scope and custody

Independent assessment of Template's ended Tree1 lower-observer preparation. I authored earlier F346 producer proposals and assessed the separate core source, but did not author these lower images or tests. Prior work is disclosed context, not independently recertified here. Read lower-observer-source/HND first, full changed source/diffs, before images, tests, source proof and selected private feasibility scope.

Packet root is `.claude/scratch/F-X346-parser-positions-feasibility-20261122/lower-observer-source/`. All19 manifest members authenticate against `67ec0ce73d0ec5f9ff98b63f7d2861cae18e784e4f16cd3cccf6229e172db316`. Prepared document is1458798 bytes, `b8c4160888c31d4f14bb414dbb984ebc379adaecdc89bcc3404aefe79598fe59`. Prepared text is2162916 bytes, `7268c4910029c83cdd4a2276101fac61eddf8b31b111300973c1be416c70f5c1`. Both match the expressly authorized private-tree files directly.

The retained before/prepared rosters have5567 identical memberships and modes, with only these two source identities changed. The actual private core file remains `621dfd8210f9d7d8f67ed15a246694cb6afabe9bb073f3871157645d1f4bc98e`,44342 bytes, with14 test attributes. This independently confirms the named protected core identity, not a fresh hash of every other tree file. All four directional diffs reconstruct complete destination images in memory.

The entire prior text test suffix is byte-identical. There are367 old and four additive text tests. Source: packet SOURCE-PROOF.json:1 and the complete text.before.rs/text.prepared.rs images.

Below, T denotes packet text.prepared.rs and D denotes document.prepared.rs. B denotes the matching before image.

## Finding

### D1. The new coordinator omits the ordinary standalone root validation

At `.claude/scratch/F-X346-parser-positions-feasibility-20261122/lower-observer-source/text.prepared.rs:21702`, the observation coordinator calls broad admit_word_source, then builds its own Reader. It returns after parsing the first paragraph at `:21725`, or immediately after the first empty paragraph at `:21741`, without validating the rest as a single standalone owner before returning at `:21754`.

Ordinary from_xml_fragment instead reaches from_xml_fragment_with_properties and validate_word_owner_fragment(xml,b"p",false). Its root_seen check rejects a second root. Sources: packet text.before.rs:21193, :21229 and :39 through :81. The general admission used by the new coordinator does not supply that contract: admit_word_input_classified wraps the supplied fragments in an admission envelope at packet document.prepared.rs:9466, allowing multiple sibling input elements to be admitted as fragment work.

A concrete source counterpath is two empty qualified Word paragraphs in one supplied buffer, for example `<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/><w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`. After general admission, the new coordinator can return the first paragraph from its Empty branch. Ordinary standalone validation rejects the second root. No execution of this counterpath is claimed.

This is not merely absent inherited-input qualification or one of the disclosed nested observation gaps. It changes the coordinator's standalone admission boundary even with ordinary explicit declarations, contrary to the selected preservation of ordinary admission and old Results. The current four tests compare models only for single-root inputs and do not cover this difference. Sources: `.claude/plans/F-X346-design.md`, Private parser-position feasibility exception, and packet HND.md, Prepared source and Exact gaps.

Recommendation: preserve the substantive standalone-owner validation with actual inherited context, without offset-changing namespace insertion or a second competing validator. Retain its reached error order and add a genuine multiple-root parity control. Exact factoring/priority should be selected separately, not silently inserted during this review.

## Producer and observation semantics

The cursor's new capture_element_in route is substantive. With birth absent it selects the old plain/mapped path. With birth present it requests the actual core's independent birth result while retaining the existing Field map and map construction loops. Early missing Field input/registry can still capture birth without inventing a Field channel. Sources: D:3384, :3495 and :3525. No unavailable generic capture implementation is claimed.

The parser's accepted metadata pass records the qualified direct name value using its actual borrowed attribute/event displacement at T:12988 and legacy_name_value_position at T:15370. It does not search for equal name text. Decoded name and lexical value span remain distinct. Empty name retains Some(empty range,empty String), while absent semantic name remains None. A named but unproved value range omits the observation rather than fabricating None.

Actual run births, copied boundaries and ComplexSourceAssembly part kinds transport offsets to the original supplied paragraph slice. The observer accepts name geometry only within the same actual begin and uses the exact begin/end event positions. Sources: T:15112, :15236, :15254 and :16044. Metadata failures retain the first pending value and stop disposable observation growth. The coordinator checks that Pending only after the old paragraph parse returns successfully at T:21748. No genuine allocation-failure producer control has run or been supplied.

The five-input paragraph core carries the observer through WordParagraphReadOutput rather than another positional argument. Existing initializers pass None. Name coordinate recording without an observer is scalar cfg(test) work, not a new output authority or normal-build API. The actual external test inventory comprises the two cfg(test) observation types and cfg(test) coordinator. The normally compiled private cursor factoring is separately disclosed.

## Bookmark policy and unchanged ordinary projection

The old own-bookmark recognizer is factored into substantive shell/scope checks, while retaining ordinary internal-start selection. Observation separately selects internal or surrounding candidates and records actual marker byte positions. More than one matching local candidate is Ambiguous, and failed pair/scope/adjacency proof is not upgraded to Owned. Sources: T:16550 through :16770.

The surrounding branch requires the same nonempty form name, exact two-marker ID pair, correct end boundary, matching scope, shell checks and whitespace-only physical gaps adjacent to the actual run windows. It does not create ordinary parser admission for surrounding ownership or treat name equality alone as authority. Distinct physical Fields retain separate geometry even with equal names/XML. These are source mechanisms, not executed fixture outcomes.

## Tests, finite gaps and limits

The four additive tests at T:32397 onward use genuine form constructors/XML for text, checkbox and dropdown, escaped versus decoded names, physical positions, internal/surrounding/ambiguous markers, absent/empty/duplicate/malformed states and inherited alias/BOM/Start-form name. They do not set refusal flags, fabricate Source objects or assign observation Pending. First real constructor/admission/assertion failures remain possible until execution. No compilation or passing body is inferred here.

The HND expressly discloses omission of nested accepted forms and unsupported non-Run transcript chunks. The vector is consequently a partial observation, not a complete accepted-field inventory. A nested parser event is not emitted early as an independently successful enclosing owner. These finite gaps remain B2 work and are not counted again as new defects merely because this source does not close the whole plan.

Linear birth/marker lookup, actual shell reparses, context storage, growth/copy/peak and Source/F362 funding remain real costs. No latency, allocator coverage, full namespace corner-case closure, complete old-error characterization or provider readiness follows from the source. D1 requires correction despite those honest broader limits.

## Activity and disposition

Read ordinary source. No source or shared record was changed. Only this report was written after confirming its path absent and untracked. Direct metadata hashing, roster/image comparison and in-memory patch reconstruction were used. No Cargo, runtime/test execution, target, saved helper/script, project import, controller, process record, probe, held tree or stopped alias task was accessed.

Return D1 for Root disposition and separate remediation. No additional smell or nitpick is established. No full B2, F355/F346 provider, SourceReady or formal/final result is claimed. End source review.
