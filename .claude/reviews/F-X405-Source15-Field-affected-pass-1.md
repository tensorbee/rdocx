# F-X405 Source15 Field affected pass1

**Reviewed**: the complete19075-byte Source14-to-Source15 diff in three lower files and its affected callers and regression control.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Binding and independence

Read HANDOVER first and authenticated all35 members of `.claude/scratch/F-X405-implementation-checkpoint15-20261201/MANIFEST.json`, SHA-256 `f3d4dbaedcf2e5edafb97cf5c45c6a50cdc8c545a585602bfa97e5a299e83f2f`. Independently matched all355 current worker source hashes and modes to Source15, including map `b7f52c4fb3126c489622cc9498661fa412ec58bca6c11a852e2df55690d4b865`, configuration30 and HLD5. Exactly text.rs, content_control.rs and revision.rs differ from Source14. The frozen inverse replay equals each beforeimage, and regenerating the full unified diff from the frozen images yields OWNED.diff exactly. Progress is `21fa1255f6d43671f913a0162a99a394d70e8e5a0728f2815d4456948466174b`. The canonical Root plan remains `89645b8dbd9bcd6ae9156b622e23c5221abcf2a26e3300f8cc42daa56e02abf1`.

This is an independent affected implementation review of Q1762/Q1763 remediation. I authored neither this Rust nor its paragraph callback fixture. My separate Q1757 prose and C2/C6 proposal are excluded. Source citations below refer to the authenticated Source15 afterimages. Root and worker shared state retain F-X405 in-progress. Only this review file was written. No compiler, Native execution, target inspection or source mutation was performed.

## Defects

None established in this bounded increment.

## Smells

None established in this bounded increment.

## Nitpicks

None established in this bounded increment.

## Compiler and ownership repair assessed

The actual Source14 CHECK diagnostics were read as failed compiler evidence, not semantic RED. Its undeclared replay/template operands, wrong tuple arguments, unresolved closure error types, Vec-versus-slice return and test caller migration failures have corresponding concrete Source15 repairs.

At `crates/rdocx-oxml/src/text.rs:24682`, the mixed writer now uses `template_capture.as_ref()` for the existing Word capture and the separate Body operand for RunCaptureContext. Both segment writes retain that context, and both nested Field writer variants retain body_work. The change supplies actual operands rather than changing the work-owner policy.

At `crates/rdocx-oxml/src/text.rs:8567`, the legacy setter evaluates its original Result before finalization. It borrows the optional owned capture through finish at8568, leaving the capture borrow valid for the acceptance check at8569. The successful value is returned only afterward. Existing validation, selection and recursive mutation order are unchanged by this repair. Explicit closure Result types at8497,8932,8967,24237 and24291 select the existing OxmlError carrier. The source slice returned at8935 still borrows the original Field, while the owned capture remains alive through the writer Result and final success check.

The test-only detached adapter at `crates/rdocx-oxml/src/text.rs:4715` destructures the actual owner-bearing result and finishes its owner before returning the detached Field. The existing publication-range test at39503 retains its owner until after its original assertions. The three segment test calls at52040,52052 and52064 supply the actual RunCaptureContext shape with independent None operands. Their existing fixtures and assertions are retained.

At `crates/rdocx-oxml/src/content_control.rs:1827`, actual source matching now receives its available capture. Publication budget and preflight at2769 and2806 preserve that operand, including nested Control preflight at2868 and their contextual entry calls at2934/2939. Existing matching errors still follow the old resource-refused/fallback split. No fresh Field owner is introduced on these inherited calls.

At `crates/rdocx-oxml/src/revision.rs:1577`, the independent legacy role-override method uses None instead of the nonexistent replay variable. That method has no replay or Body-parent parameter. This repair does not claim completion of the separately pending contextual Revision work.

These are source-level closure assessments. Standalone syntax success and correspondence with old diagnostics do not establish that Source15 compiles.

## Paragraph parent repair and control assessed

The five actual calls in the substantive paragraph mapped-content emitter now forward replay.capture, separately from WordOperationWork:

- Untouched physical span raw output at `crates/rdocx-oxml/src/text.rs:23945`.
- Edited-span Publication and Source writers at23965 and23973.
- Single synthetic Field writer at24014.
- Mixed Field run writer at24052.

This was checked against the surrounding branches, not inferred from wrapper matches in the census. The raw route checks the supplied capture before transport at24622. The detached and single writer routes reuse an inherited capture at24445/25195 and only acquire when the actual operand is None. Mixed segment and Field calls retain the same operand. No equal-byte rule, new parser, quota setter or alternate owner is added by this repair.

The new ordinary test at `crates/rdocx-oxml/src/text.rs:42547` establishes three intended branch premises before refusal: an actual unchanged physical span at42576, a simple Field without a span at42583, and a mixed two-content run without a physical span at42586. It covers Source and Publication roles. Each shape first requires healthy same-parent output and an independent None output. Its parent is clear before entering the substantive prepared paragraph writer at42618.

The sink appends the actual first nonempty prefix write before invoking the existing held-Field namespace producer at42563. Its write returns ordinary success at42565. The producer reads the real Field raw source and retained bindings, verifies the first declaration insertion and repeats that substantive closure until its actual sticky refusal. It does not assign a quota, counter or refusal bit. The paragraph initial parent gate at23624 precedes the prefix write at23716, so this interleaving addresses a refusal that the initial gate alone cannot catch.

The inherited arm requires the Body refusal and forbids OLD cached bytes in the sink at42628, preventing a later paragraph-only error from masking successful cached Field output. It also checks unchanged held paragraph state. The partner at42643 requires genuine independent None success while an unrelated capture is exhausted at the same output boundary. Thus the test distinguishes dropping the inherited operand from intentional independence. The mixed route can encounter the refusal in its segment producer before reaching its nested Field call. Static operand tracing, rather than a runtime claim about that nested call, covers that continuation.

The test is uncompiled and unrun in the sealed Source15 source packet. It does not exercise the edited-span Source/Publication branch pair. Those two operands have source-level closure here and remain subject to future directed runtime coverage. No assertion that all five branches ran is made.

## Preservation and limits

All old test names and order remain:24 Control,44 Revision and392 text tests. The complete diff preserves their literals, numeric fixture operands and substantive assertions. Exactly one text test is added. The other352 source hashes are unchanged, including Native comparison/properties, upper Source13/Q1756 code and Q1757 shipping debug/save bodies. The packet also retains the old regression suffix and four Q1719 gates without change.

No additional correctness, panic, OOXML, contract, test-integrity or structural defect was established in the affected changes. The remaining full Field, ordered, Revision, placeholder, generated/property, Native, save/comment, observation, HLD, LOCAL and final-provider obligations remain pending. Q1757 is known separate pending work and is not counted again here.

The separate Source15 CHECK material review concerns permission and capture design, not a compiler outcome. Any actual ended Root CHECK must be assessed from its own child/outer results and logs. This clean affected source review neither qualifies semantic controls nor replaces the full feature microscope or completion gates.

Defects: **0**. Smells: **0**. Nitpicks: **0**. End of review pass.
