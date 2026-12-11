# F387 Q2588 direct old error fixture source review

Defects: 0. Smells: 0. Nitpicks: 0.

Independent affected source audit of `.claude/scratch/F-X387-Q2588-DIRECT-OLD-ERROR-FIXTURE1-20261205`, HANDOVER read first. All44 manifest members authenticate. Whole source prefix/suffix proves only the existing scanner body changes. Complete forward/inverse payloads reconstruct both images. SOURCE17/355/TRACKED7109 differ only at Text. Production, shared helper, other38 bodies and all roster names stay exact. No source, runtime, target or state action.

The previous nested bad-property document is retained byte-for-byte under its new variable name at packet `text.AFTER.rs:75151`. Ordinary/observed model and serialization parity, plus the exact original SDT bytes, remain explicit at `:75154-75161`. The source supports this old opaque fallback: `SOURCE/crates/rdocx-oxml/src/content_control.rs:2648-2677` calls the real SDT decoder and converts its ordinary error to None through `.ok()?`. The test correctly avoids claiming omitted sdtPr is the unique cause. No accepted raw input is silently discarded or promoted to a typed healthy handback.

The deciding error fixture at `text.AFTER.rs:75164` contains a supported Field/SDT with successful content first, followed by an actual direct paragraph Run with the invalid numeric property. This uses the real propagation boundary: `text.AFTER.rs:20062-20089` returns the CT_R property-reader Result, and `:18738-18747` propagates the scoped rPr parse with `?`. The concrete size value is invalid under `SOURCE/crates/rdocx-oxml/src/run_properties.rs:4132-4136`. It therefore does not rely on an SDT-local error escaping a None-returning decoder.

The complete previous `unwrap_err`, error-string equality and genuine earlier protection-work suffix remain byteexact at `text.AFTER.rs:75165-75169`. Ordinary None observation is still the real ordinary API, with a separate requested FieldInputReadObservation for the observed call. No synthetic work or modified Result/Source policy is introduced. The earlier missing-author negative and supported author-positive helper call remain exact at `:75147-75150`.

This closes the fixture's old-Result domain distinction at source level. The changed case is unrun and no five-case/full39/provider or product acceptance is awarded. Independent method review is a separate pass. END.
