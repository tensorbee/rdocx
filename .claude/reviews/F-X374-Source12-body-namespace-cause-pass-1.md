# F-X374, Source12 body namespace cause, pass 1

**Reviewed**: Actual ordinary Body XML roundtrip failure, lower drawing capture/context publication and Native preparation/readback source closure.
**Verdict**: 1 confirmed defect, 0 smells, 0 nitpicks. Reserve Q-S961-INT-1858 for read-time drawing namespace closure changing an unchanged physical Body. The exact internal Native readback arm is not newly observed.

## Evidence and scope

Read Source12 HANDOVER first and the actual test body, raw execution output and BODY-XML-READBACK. Authenticated execution38 manifest `44660a73d5e26457eb27c694a0d828df41c151aeacf0f5f66fb609fdb55da576` and all37 textual members. The binary payload was excluded without reading or executing it. Root actual3975wait1, LIB0, sole catalogue0 and BODY101 are retained. The compiler lane is released.

Actual three Body owner scans and held source/candidate model/package invariants pass before the string equality at Native61760. The complete canonical Body changes from930 to1090 bytes. The only aligned lexical insertion is xmlns:r plus xmlns:wp on the pre-existing wp:inline start. Before FNV14593708659122266589 equals the Source11 original StoryId fingerprint, while after is10184831111886052604. The alignment and hashes establish a real whole-owner difference. They supply no declaration-origin or input-authority certificate.

Authenticated the actual five-source closure against Source12: Native46de36aa, field88ce81c0, lower document81dfcc3f, text13cce164 and drawing680f1027. No source changed. N citations below mean the F374 worker's `crates/rdocx/src/document.rs`, D its `crates/rdocx-oxml/src/document.rs`, T its `crates/rdocx-oxml/src/text.rs` and G its `crates/rdocx-oxml/src/drawing.rs`, all under `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x374-codex`.

## Defects

### Q-S961-INT-1858, ordinary readback closes retained drawing dependencies against writer state

`crates/rdocx-oxml/src/text.rs:12256`
`crates/rdocx-oxml/src/drawing.rs:2562`

The fresh picture is a structured Inline with raw_xml=None from G1441-1455, inside one drawing/run/paragraph authored at N46406-46447. Its ordinary structured writer G1621-1632 emits distT/B/L/R, and does not add local r/wp unless the separately enabled note-preparation emission is present. Ordinary main-part output already binds these prefixes at the actual document root. The before Body shows precisely this ordinary structured form.

The real drawing reader distinguishes all current bindings from bindings LOST when regenerating the drawing wrapper at G2471-2494. It captures the original Inline bytes at G2510-2519. The first all-binding closure at G2521 is a temporary scoped parse buffer. The actual stored-buffer closure at G2545 uses ONLY lost_bindings, with genuine capture correspondence. That distinction correctly permits unchanged ancestor declarations to remain outside the retained inline.

The next call at G2562 invokes raw_with_captured_context before storing inl.raw_xml at G2569. T12231-12245 accepts the actual RawMcCapture and resolves its granted context. After subtracting the already performed closure's real uses, T12256 selects destination from emitted_bindings(), a writer-state stack. T12258-12266 then closes every remaining namespace use absent from that destination onto the retained raw root. In an ordinary reader outside an emitted writer scope, that destination is empty even though the physical parsed document still provides r/wp. The helper consequently materializes these two ancestor-provided dependencies on wp:inline. This is the first concrete storage-producing namespace insertion in this path, after the earlier lost-binding-aware closure.

This RawMcCapture path is not restricted to documents with nonempty mc:Ignorable. CT_Document::from_xml at D17522 admits with RawMcDelivery::Retained through D11255, constructs a retained raw context at D12392-12412, and passes its actual controls_for input at D17557-17563. The cursor carries raw_mc at D5338-5347. During ordinary drawing capture, has_raw_context at D4773 and the actual captured-source translation D4880-4920 preserve that context even without Field observation. resolved at D4230-4283 can return a valid empty grant vector. T12245 does not stop on empty grants before its namespace dependency closure. Thus the ordinary no-MC fixture can reach this insertion law without a new Source or diagnostic hook.

Once stored, G1608-1615 writes the retained raw inline verbatim. Therefore the locally inserted160 bytes persist into ordinary canonical serialization. This is not loss of the authored default picture name, a changed drawing identifier, a semantic geometry change or a new picture. The actual output and the concrete source insertion agree on names, URIs, location and byte count.

The defect is using unrelated emitted-writer state to decide same-owner READ storage closure without preserving its genuine retained ancestor relationship. It creates byte-sensitive owner instability during mandatory preparation of an otherwise unchanged supported source. The original strict owner guard is correctly sensitive to that real difference. Suppressing the guard or treating equal IDs as model proof would conceal the defect.

## Native path, observations versus inference

The Source12 test's real canonical-before, clone/preparation, canonical-after and prepared-package scans establish the accepted real input and changed physical Body. The stage output records drawing canonicalization and later flush. It does not identify the exact source_blocks-versus-authoritative-parser readback arm and is not treated as such.

Source establishes the relevant shared readback path. Current drawing canonicalization obtains actual authored slots and IDs at N31224-31259. Its no-op decision at N31261-31268 requires not only identical ID bytes but a genuine current parsed-model proof. Fresh structured Inline and parsed retained Inline are distinct real models. If that certificate fails, both normal readback alternatives at N31292-31323 install an actual parsed model. The lower capture/context producer above is common to those ordinary parses. Final flush at N35246-35311 separately evaluates real parsed-model equality and at N35383-35413 serializes the actual current model. Raw namespace bytes then follow the normal raw writer.

That source-backed chain explains a concrete producer of exactly the observed difference. The particular Native installer arm remains an inference boundary, not a recorded runtime branch fact. No additional branch observation is required to justify a bounded ordinary lower roundtrip regression for this shared producer. Exact stale-regression closure still requires the real original locator/from_range test after a reviewed repair, including all previously unvisited tails.

## Bounded remediation direction and compatibility proof required

Keep strict fingerprints, original locators, all preparation and current parsed-model/readback proof. Do not mark identical drawing-ID replacements as a no-op solely by XML equality. Do not refresh ordinals, reopen/pad the fixture, strip matching declarations globally or delete imported/authored local bindings.

The next normal design/source step should address the TWO actual drawing-reader consumers of raw_with_captured_context, Inline at G2562 and Anchor at G2655. Separate the actual retained reader ancestor context from a genuine future output destination. Read storage must preserve unchanged physical-owner bytes when the real same-part ancestor remains available, while genuine wrapper-lost dependencies and MC context remain captured. A later standalone or moved publication still has to close the actual dependencies at its real producer. Any omission of a newly inserted closure requires its actual producer/copy/context handback, never URI equality or an output substring as origin authority.

Passing actual ancestor bindings alone and then allowing the standalone raw writer to emit unbound names is NOT a complete repair. Conversely, retaining blanket closure in model bytes and surgically stripping it after whole-part output is not selected. The minimal coherent contract needs both same-owner readback and standalone/moved consumers explicitly closed, preserving real old errors, maps, namespace uses, paid work and captured unknown bytes. Existing lost_bindings, capture maps and actual closure-use handbacks are substantive seams to reuse. No public API expansion or new origin flag is justified merely by this report.

Use an ordinary existing-module lower test with the exact authored structured picture and real whole-document parse/write under its actual r/wp parent, plus the exact Source12 Native Body roundtrip and original Source11 strict locator case. Required protection partners are imported explicit identical declarations, alias/foreign/local-shadow contexts, real drawing-wrapper lost bindings, standalone/moved Inline and Anchor, unknown payload and actual MC/namespace refusal. Do not weaken existing ordinary closure tests at T57986/T58004, which preserve actual old errors and exact closed output with their work observations. No observer/controller/process route is needed.

This is a bounded material contract/remediation recommendation, not a source patch or a claim that any suggested operand alone qualifies every caller. Root should adopt and obtain independent closure assessment before implementation. The exact Native arm may remain unobserved while the common lower producer is tested normally. Failed/unvisited semantic tails remain explicit throughout.

## Smells

None.

## Nitpicks

None.

## Qualification boundary

The observed Body equality failure is genuine but does not alone certify original from_range, companion exhaustion/atomicity, standalone compatibility, whole F374 LOCAL or final acceptance. Source12 adds only an ordinary test, and production remains the Source6 closure. Historical finite10, field88, F378/F380 and all baselines remain unchanged. No semantic RED for an unexecuted repair, runtime branch identity, namespace origin or source funding is inferred from the aligned bytes.

Only this report was written. No source, plan, progress, Cargo/runtime, target, executable, private controller, environment query, process inspection, probe or held worktree was used or changed. Review END and return to Root.
