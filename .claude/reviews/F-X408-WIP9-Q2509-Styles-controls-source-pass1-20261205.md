# F408 Q2509 Styles controls source review, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Independent affected review of the two additive controls authored by b2. No product, source, scratch, progress, state, target, ENV or runtime changes were made. No helper, compiler or test was executed.

Authenticated all81 PROJECT manifest members, manifest16646 SHA266b5772aad2d4047a341c289a5f9177a603fe745cbe3d48536fbe377a67d61e. Actual Styles707328 SHAd072d0174e3cf042765579c39deb5116177cea5e5557472ae15c65955707be02. Independently applied complete forward/inverse patches in memory. Removing the two added bodies and their separating newline restores whole prior Styles. All26 body pins match actual complete source slices. Source23/product355/full8249 change only Styles, with config30/HLD5/raw index/stage-NUL/modes exact. Existing production and prior24 controls remain unchanged.

## Real observation drivers

The parse closures consume the actual root through the existing Reader, derive scope/bindings from that root and invoke CT_SectPr::from_xml_with_styles_observation. They do not assign a row, interval, selection or generation. The writer uses existing StylesWriteOutput, its Cell position and StylesWriterObservation through the real section writer. The driver records position only after the underlying Vec write succeeds at `.claude/scratch/F-X408-WIP9-Q2509-STYLES-CONTROLS-20261205/SOURCE/crates/rdocx-oxml/src/styles.rs:32`. The observed/ordinary XML Results and full bytes must agree.

The local closure/borrow lifetimes permit the actual writer to be consumed only after the observer loan ends. The tests use existing crate-private APIs from the existing Styles test module. No new production visibility, observer type, bank, counter, Source handle or publication capability is introduced.

## Retained, edited and appended column intervals

The first control starts at `.claude/scratch/F-X408-WIP9-Q2509-STYLES-CONTROLS-20261205/SOURCE/crates/rdocx-oxml/src/styles.rs:17199`. Its four aligned/legacy and unchanged/edited combinations retain opaque root attributes, comments and tail bytes. Initial selected Column read rows must slice the exact two supplied tokens. Editing the first width and appending a real typed third column exercise retained replacement and generated append paths.

The test consumes actual emitted rows, requires exact count/items and monotonic physical output ranges, and compares each slice against one complete expected col token. It also checks the actual Section11 parent row/generation and independently rereads the emitted output. Read source intervals must equal the emitted intervals, so a whole cols subtree cannot satisfy these assertions merely because its typed model matches. The genuine parent frame is entered at `.claude/scratch/F-X408-WIP9-Q2509-STYLES-CONTROLS-20261205/SOURCE/crates/rdocx-oxml/src/document.rs:14311`. Token-relative rows are published only after the actual raw output write succeeds at `.claude/scratch/F-X408-WIP9-Q2509-STYLES-CONTROLS-20261205/SOURCE/crates/rdocx-oxml/src/document.rs:12867`.

The test does not fabricate copied/published rows or claim complete Styles consumer acceptance from emitted/read equality. Existing consumer ownership/copy duties remain separate.

## Nested assignment and actual qualification refusal

The second control starts at `.claude/scratch/F-X408-WIP9-Q2509-STYLES-CONTROLS-20261205/SOURCE/crates/rdocx-oxml/src/styles.rs:17293`. A genuine Empty Word col lies inside two opaque wrappers. The existing permissive reader still creates three model columns while marking the actual nested source row Unproved. This matches the real depth-sensitive assigned callback at `.claude/scratch/F-X408-WIP9-Q2509-STYLES-CONTROLS-20261205/SOURCE/crates/rdocx-oxml/src/document.rs:13606`.

Editing the nested ordinal reaches the retained token producer and preserves both wrappers and opaque attributes. The actual producer's non-direct interval invokes decline at `.claude/scratch/F-X408-WIP9-Q2509-STYLES-CONTROLS-20261205/SOURCE/crates/rdocx-oxml/src/document.rs:12870`. The test requires veto, no remaining Selected Columns row and a genuinely emitted direct-column prefix still present as Unproved. That distinguishes a real producer traversal/refusal from an unused observer or synthetic error.

The consumer is then called with an actual Section root index/generation obtained from those same producer rows. selected_merge_staged must refuse the vetoed owner, consistent with its existing pending/veto gate at `.claude/scratch/F-X408-WIP9-Q2509-STYLES-CONTROLS-20261205/SOURCE/crates/rdocx-oxml/src/styles.rs:2421`. Ordinary serialization remains successful and equal. Independent reread retains the nested Unproved selection and no emitted claim. Successful XML/model reconstruction therefore cannot heal missing Styles qualification or grant Source authority.

## Limits

The current two controls and whole26 are uncompiled and unrun. Prior24 actual WIP8 outcomes are historical applicability only. The tests establish no Some-work budget result, full Styles publication/copy acceptance, Source authority, complete provider or final feature qualification. Existing six Source consumers and all scoped/final/public-input/layout/resource/49 obligations remain Root gates. No new runtime authority is inferred. Review ENDED.
