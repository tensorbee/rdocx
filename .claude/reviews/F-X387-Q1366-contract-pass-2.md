# F387 Q1366 producer contract review, pass2

**Verdict: 1 defect, 0 smells, 0 nitpicks.** The immutable observation now reaches the proposed ordered parser, but the stated root paragraph read carrier cannot transport it into actual adoption. Q1369's affected handoff remains unclosed. This is contract review only, not source approval or runtime qualification.

## Scope and authenticated identities

Read the successor HANDOVER, full Q1369 amendment, caller migration, both affected diffs, relevant complete producer/seam clauses and the actual unchanged lower parser/adoption sites. Authenticated all20 payloads against manifestb285e0118a1a70daeb08f333b7ace2e21430015ebf2d3db4440c70207cd72c38 and all29 inherited worker plus six lower source pins. The complete candidate is1a53f05c6928a156678f8afca672a58d897714ab9d57d1bd3f2605fc02fde2be,368214 bytes. Its before-image exactly matches canonical42026b990a09e21053b555819ce23c9969ce7cbaad176ccf2b008b4f9f218cbb.

Authenticated the unchanged predecessor15 payloads and independently applied both affected amendment/seam patches. Exact full-plan forward and inverse recover the supplied images. The three declared canonical replacements reproduce the complete image's retained prefix. Original27 literal, command, caller-census and discriminator files are byte-exact to the predecessor. The prior assessment of those unchanged clauses and905 census lines carries forward through authenticated unchanged source, rather than being claimed as a fresh full implementation microscope.

Worker comparison remainsfcc88369ae5b91a578edde485c60e66d7b87caf20a957d2c97afe3757cb5a994 and properties6a6830c098f8e8ceb4521dfaba605c98610abe4f616ba357789f2debb4f47dc1. The relevant lower text.rs is558c79bbf65cfecd54078bdc00c4ded850126a9eece325d6ce47264c28c3fb51 under /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex. No proposed type or callable is represented as already implemented or compiled.

I did not author this successor producer mechanism. This affected review is independent of its author. Only this review file was written. No source, scratch, plan, progress, status, Cargo, controller, target, process or UI action occurred.

## Defect

### D1, the root CT_P read operand still loses Completed observation

`.claude/scratch/F-X387-Q1369-producer-proposal2-20261129/IMPLEMENTATION-SEAMS.md:64` explicitly selects `WordParagraphReadOutput<'a>.producer: Option<&'a mut FieldProducerConstructor>`. That remains unchanged in the successor. The constructor's complete stated fields are inputs, controls, completed_consumed and complete at `AMENDMENT.md:106-110`. None stores the completed immutable observation or the Initial/Completed/Incomplete mode.

The new ordered parser does receive that mode at `Q1369-AMENDMENT.md:85-90`, and its nested `FieldProducerRead` correctly contains the borrowed mode at `:98-105`. But that context cannot be passed through the stated root paragraph output operand. The prose at `:108` says the parser creates and forwards the same context, while `:138-140` requires every actual construction/adoption context to pass its mode and share the single consumption bitmap. The root carrier's concrete type supplies neither the mode nor its observation reference. Creating a local FieldProducerRead in the caller does not make it an operand of the root CT_P read loop.

This is the actual required route, not an unrelated compatibility reader. The existing ordered parser at frozen `crates/rdocx-oxml/src/text.rs:13105` creates the synthetic wrapper, then delegates the mapped branch to CT_P::from_xml_with_revision_facts at `:13132` and the ordinary branch to the prefix/root reader. The shared revision-facts adapter at `:21998` constructs WordParagraphReadOutput. The substantive CT_P read loop receives/destructures that output at `:22022`, and performs actual typed-control adoption at `:22205`. That loop must possess the observation to call the newly specified adopt_control and nested observed control/revision cores. A mutable constructor-only sink cannot recover it from its consumed-bit vector. A recorder lookup, implicit global mode, or another parse would contradict the successor's explicit handoff.

Close this one concrete root carrier and its real mapped/unmapped callers before adoption. A bounded correction is to select `producer: Option<FieldProducerRead<'a>>` in the existing private WordParagraphReadOutput, construct the complete short-lived context in the observed parser, and route both observed mapped/unmapped branches through the same substantive CT_P read core with their old cursor/root/prefix operands intact. The CT_P adoption loop can then reborrow the actual constructor and immutable Completed observation for its real nested calls. Existing compatibility/exhaustive initializers must explicitly remain None. Alternatively name another actual private root-read operand with the same complete data and enumerate its actual callers. Do not leave both contradictory carrier prescriptions in the effective plan.

Keep the existing old parser Results/order, caller-owned Arc lifetime, synthetic-wrapper coordinate correction, exact full-control matching, generated-origin rules and shared bitmap. Missing data must remain Incomplete, not be changed to Initial or silently accepted for a mandatory supported positive. This is the remaining concrete normalization handoff defect, not evidence that the selected immutable observation/cache itself is invalid. No new finding ID is allocated by this review.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Other affected assessment and limits

No additional finding established. Q1369-AMENDMENT.md:12-48 now supplies resolved output coverage, direct original input/path/range/constructor metadata and generated/source opening overlays as actual data. A scalar recorder frame is no longer the proposed parser operand. Completed versus Initial versus Incomplete is explicit, including observed zero-control normalization and missing snapshot behavior.

The completion method/cache at:57-68 accepts only completed immutable frames, resolves actual sparse piece/control membership, preserves repeated output occurrences and shares the cached Arc on repeat. The caller sequence at:70-78 releases the recorder lock before the old parse and registry operations, retains one owning Arc through parsing, and installs rebuilt provenance only after the old successful parse/identity checks. Nested contexts and direct origin Arcs avoid borrowed-recorder/model/XML retention and prior observation chains. The root carrier correction must preserve these properties.

The exact-span adoption mode and transient per-parse consumption vector at:124-140 distinguish generated, repeated and nested controls and require complete consumption. The vector does not become retained Field history. Work accounting at:118 explicitly charges consulted slices, intervals, overlays, metadata bytes and cache/index visits. It neither scans a whole receipt per frame nor claims free parsing, arbitrary linearity, Source authority or renewed numerical allowance. Actual implementation still must prove the specified cache/mode/index/error behavior and every initializer/caller migration.

Unchanged producer ordering, legacy versus passive/enforcing sink choice, otherwise-discarded writer Result, constructor transport, final receipt frame, old source-map roles and first-error/pending policy remain as previously assessed. So do the original27/44/A1-A12/Q195/Q1310/Q1305/N194 obligations, G/P and dual original-biased consumers, strict/raw remainder, sparse extraction and restoration, public observation API compatibility and all final riders. No actual supported-positive completion, compiled helper, runtime GREEN, sensitivity kill, Source credit or approval follows this review. Correct D1, obtain a different affected assessment and Root adoption, then perform ordinary source/test preflight and qualification.

Review END. No remediation performed.
