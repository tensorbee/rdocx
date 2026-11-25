# F-X389 repeat identity pass 1

Ended independent actual-frontier and bounded source disposition. Defects: 1. Smells: 0. Nitpicks: 0.

## Actual evidence

Read the diagnostic HANDOVER first. Authenticated all 18 ordinary members of active F389 worker packet `.claude/scratch/F-X389-q924-repeat-diagnostics-run1-20261125`, manifest SHA-256 `fc55aecd9678be099c7900555ff177bdeaee9b646a37c7368c237435863b5dd6`. Also read and authenticated the 20 ordinary members of the earlier `F-X389-q924-runtime1-20261125`, manifest `d3a070b45d3c23b58fe313e33d2b83cd8af93d3da68b8a5cf0f68fad421dc0a6`. Artifact files are descriptors. No executable or target artifact was queried, opened or executed.

The earlier run establishes successful CHECK/build/catalogue and an unlabelled later failure, not which resolution failed. Its HANDOVER wording claiming both literal branches is superseded by the labelled diagnostic run. Preserve both seals. The diagnostic has a positive exact catalogue and body exit 101, with nine source pins unchanged. Four VML cases finish. For the first DrawingML direct-body gain, Reject finishes its full lifecycle. Accept passes its literal saved/reopened destination checks, then its second comparison installs two empty-text Body revisions by author Repeat: deletion ID 0 and insertion ID 1. The remaining three DML cases, BASIC72 followup and alias18 are unqualified in these runs.

Independently joined `ACTUAL-JOIN.json` to the labelled actual raw `BOX.stderr:7153`. Joined its exact installed main XML, extracted the whole deleted and inserted runs and verified their recorded hashes. Deleted run SHA-256 is `303adbf3d46dc494ea1c366a24d4592a6cf5f5115da9c002f0cb6f42a9ff94c4`, inserted run SHA-256 is `4a50437781a7fb87b8450bae53225fb00412f6e628520019c5ce853a7fcf2cb2`. They are byte equal after exactly one replacement of drawing docPr ID 10 with ID 9. Geometry, names, source attributes, namespace declarations, textbox contents and local hyperlink are identical in those extracted runs. This establishes the finite output discriminator, not its earliest generating operation.

## D1, semantic run comparison treats generated drawing identity as content

`crates/rdocx/src/comparison.rs:24529-24534`, `:3473-3490`, `:9972-9991`, `:1464`, and `crates/rdocx/src/document.rs:7907-7983` in the diagnostic worker epoch.

`run_content_signature` formats `drawing_signature`, which retains inline and anchor `doc_pr_id`. Thus a run whose only difference is drawing ID 10 versus 9 compares unequal and can generate whole-drawing deletion/insertion. That is exactly the finite difference in the actual failed repeat output.

The normal tracked-output writer calls `uniquify_drawing_ids_in_xml`. Its existing qualified docPr scanner preserves first occurrences and renumbers duplicates from the checked maximum plus one. The input fixture uses docPr ID 9. It is therefore source-consistent that a tracked pair can acquire 10 for a duplicate while preserving drawing meaning. The packet does not capture every intermediate pending stage, so this review does not assert that this specific invocation first created the observed 10.

Existing semantic postcondition policy already distinguishes identity from meaning. `normalize_drawing_identity` sets inline and anchor docPr IDs to zero, while retaining and separately normalizing actual relationship meaning in the correct document/part context. Its consumers are actual guard-source comparison at `comparison.rs:9238-9239` and document drawing normalization through `:9994-10007`, reached by the existing package postcondition paths. Semantic run alignment currently applies a different identity policy. This permits a successful semantic destination to acquire new revisions solely from identity renumbering on the next comparison.

## Bounded remedy and exact consumer boundary

Use the existing semantic docPr-ID normalization policy for comparison-only drawing content signatures, on a clone. Keep real published IDs, duplicate-ID allocation, checked exhaustion errors and graph ownership unchanged. Preserve all other drawing fields, geometry, name, shape/textbox source, namespace dependencies, opaque metadata and current relationship identity. A genuine authored non-ID difference must continue to compare unequal.

Do not change `drawing_signature` globally or weaken `run_content_signature` globally. They also serve stricter purposes:

- `drawing_signature` feeds `reconcile_projected_drawing` at `comparison.rs:26210-26211`, which proves preservation of non-text source during projection. Keep its current identity check unless a separate explicit contract justifies a change.
- `run_content_signature` at `:14550` compares actual source content with generated typed content inside `preserve_run_source`. A semantic alignment exception must not silently grant source publication correspondence.
- `drawing_signature` also supports a diagnostic at `:26170` and its namespace-order/value tests at `:30061-30075`. Preserve those existing meanings and discriminators.

The smallest coherent separation is a private comparison-only content-signature path used by `run_signature` at `:24500-24510` and `run_signature_with_options` at `:25108-25132`. Only its Drawing arm applies the existing docPr-ID semantic transformation to the current raw-cleared signature. Its other arms preserve the existing text, Field, raw content and options policies. The source-publication call at `:14550` remains on the strict path. Inventory the real run-signature callers, including attributed units and paragraph/control alignment, so default and nondefault options do not diverge.

Reuse or extract only the docPr-ID part of the existing semantic normalizer for those two real semantic consumers. The complete `normalize_drawing_identity` cannot simply be called from a context-free String-returning signature: it additionally performs fallible document/owner-specific relationship normalization. Do not invent an empty owner, suppress its errors, remove relationships or expand this repair into graph normalization. Existing guard relationship normalization remains where its real context is available.

## Required discrimination and limits

Add bounded existing-carrier signature and public lifecycle controls that distinguish inline and anchor ID-only differences from geometry, name, namespace, opaque metadata and relationship changes. Require strict source/generated correspondence and projected non-text preservation to retain their former behavior. Prove real final package docPr uniqueness rather than writing zero into published XML. Preserve the existing namespace-order/duplicate-prefix controls, default/options alignment and first errors.

Then qualify the unchanged real DrawingML body/control gain/loss lifecycle, including both literal resolutions, actual repeat comparison with zero new revisions, nonempty outside-leaf observations, exact maps and input atomicity. Retain the earlier first postcondition failure, the unlabelled repeat frontier and this labelled Accept frontier honestly. No posthoc revision filtering, expected-value weakening, blanket namespace/relationship ignoring or model-only dependency clearing is an acceptable remedy.

This review establishes one current semantic comparison defect and an implementable bounded private policy separation. It does not execute the proposed repair, establish every drawing-ID use in every feature, close Native alias F397, claim other pending controls passed, or grant full microscope, LOCAL or sprint final acceptance. Return control for normal contract adoption and remediation.
