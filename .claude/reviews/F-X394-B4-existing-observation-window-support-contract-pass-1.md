# F-X394 B4 existing observation-window support contract pass 1

Independent bounded assessment of author393's existing-observer composition proposal. This review assesses available callability, units and observation custody. It supplies no whole-F394 approval, source grant, runtime result or complete reference algorithm. Only this review file was written.

## Evidence

Read B4 HANDOVER first, then complete PROPOSAL/PINS, applicable readiness and prior B1/B3 handovers, updated sole draft and progress. All twelve input and two output byte/hash pins authenticate. Product files were inspected from immutable Git epoch `4e0fa2a1267438f4c761822547af7f0c6f7ffe55`, not moving worker trees.

Proposal: 12119 bytes, SHA256 `a2cb4f4f176108b7707086f2fc3a55546dbdc7800f641d504663d5ed88c6b0f4`. HANDOVER: 1759 bytes, SHA256 `dfa937785d24bab2961e61a016a66a47182673ca763074bbc07a118002248f4f`. Sole draft: 262389 bytes, SHA256 `7927e0325d6752df3c636c769df6a5eaf0e2bf00c692a107e0b86e768ada087e`. Native document source: 5607457 bytes, SHA256 `2ce1806b28389af30cedd921f47f7c9e6b14db305638e0a8e24fc5e3b21efeff`. Lower document source: 1543162 bytes, SHA256 `05b310c80bf75078136dcf463375ef958cba03d878821a8ab7e44a5470e4440c`.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Assessment

The finite callable composition is supported without a new bridge. Native begin/end are inherent public debug-only methods with seven four-column rows and four extent totals. Lower writer, parse and clone begin/end functions are public under debug_assertions, so an ordinary debug dependency can expose them without enabling lower cfgtest. Actual Native tests already call lower writer APIs. See `crates/rdocx/src/document.rs:9377`, `crates/rdocx/src/document.rs:9400`, `crates/rdocx-oxml/src/document.rs:42`, `crates/rdocx-oxml/src/document.rs:153`, `crates/rdocx-oxml/src/document.rs:252`, and `crates/rdocx/src/document.rs:119817`, all at the pinned epoch. These are existing source examples, not newly executed F394 evidence.

The proposed same-thread window preserves the actual ownership protocol. Begin refuses an active window rather than resetting it. End reports absence and invalid/unfinished rows. Clone completion mismatch is detected by its own entry/completion comparison. Acquire each window explicitly, unwind only those acquired by this harness, preserve the actual operation Result, and end before inspection or serialization. The proposal's setup-failure and nested-refusal distinctions agree with `crates/rdocx/src/document.rs:9381`, `crates/rdocx/src/document.rs:9400`, `crates/rdocx-oxml/src/document.rs:42`, `crates/rdocx-oxml/src/document.rs:56`, and `crates/rdocx-oxml/src/document.rs:173`. Thread-local ownership supplies no observation of work on other threads and no installed release-latency evidence.

Native row meanings are correctly distinguished. Shared DocumentModel cloning is an Arc operation, staging clone is a whole enclosing call, owner scans and modeled routes can nest, direct content visits are item counts, and cell observations are not universally Rust errors. The actual exit predicates include result.is_ok, result.is_some and unconditional true. See `crates/rdocx/src/document.rs:9427`, `crates/rdocx/src/document.rs:17452`, `crates/rdocx/src/document.rs:22129`, `crates/rdocx/src/document.rs:26355`, `crates/rdocx/src/document.rs:27059`, `crates/rdocx/src/document.rs:27582`, and `crates/rdocx/src/document.rs:30159`. The proposal does not convert all unsuccessful-return columns into Err counts.

The writer table is accurately limited to invocation/outcome counts. The extent argument is discarded at `crates/rdocx-oxml/src/document.rs:122`. Whole/frame plus paused-context index selection is real at `crates/rdocx-oxml/src/document.rs:15565` and `crates/rdocx-oxml/src/document.rs:15611`. An ordinary whole write can enter both outer row0 and inner row4, with inner resource validation after entry. Those rows are nested producer boundaries, not two independent serializations or byte extents. Actual refused-before-writer and resource-failure examples distinguish zero writer rows from genuine entered failures at `crates/rdocx/src/document.rs:120004` and `crates/rdocx/src/document.rs:120040`.

Parse totals are offered input lengths at actual entry, including failure. Public document admission and admitted typed construction can populate different nested rows of one pipeline. Styles is the third particular reader, not every Word-part reader. See `crates/rdocx-oxml/src/document.rs:201`, `crates/rdocx-oxml/src/document.rs:15298`, `crates/rdocx-oxml/src/document.rs:15320`, and `crates/rdocx-oxml/src/styles.rs:7193`. The proposal does not call offered bytes consumed parser advances. Its separate failed-owner-read limitation is necessary: Native's error-advance update is cfgtest, while ordinary debug non-test failure marks observation invalid rather than inventing an extent. See `crates/rdocx/src/document.rs:22144` and `crates/rdocx/src/document.rs:22162`.

Clone rows cover exactly the eight named instrumented types and entry/completion events. Payload totals accrue only completed supplied text/raw extents, not all allocation, capacity, retained children or FieldSource custody. The relevant seats include `crates/rdocx-oxml/src/document.rs:69`, `crates/rdocx-oxml/src/document.rs:10333`, `crates/rdocx-oxml/src/document.rs:14543`, `crates/rdocx-oxml/src/document.rs:15250`, `crates/rdocx-oxml/src/text.rs:1920`, `crates/rdocx-oxml/src/text.rs:9996`, `crates/rdocx-oxml/src/text.rs:17663`, `crates/rdocx-oxml/src/paragraph_properties.rs:467`, and `crates/rdocx-oxml/src/run_properties.rs:736`. Shared child storage can therefore legitimately leave deeper clone rows zero.

Paused reference accounting is honestly limited. without_staging_work changes the lower writer context while pausing old staging counters, so writer odd rows remain real work. There is no corresponding primary/reference selector in the parse or clone table. Inclusive totals must stay inclusive. See `crates/rdocx/src/document.rs:10652`, `crates/rdocx-oxml/src/document.rs:294`, `crates/rdocx-oxml/src/document.rs:15565`, `crates/rdocx-oxml/src/document.rs:201`, and `crates/rdocx-oxml/src/document.rs:69`. The proposal neither subtracts assumed reference costs nor treats old six-slot pause as a global instrument pause.

The complete reference gap is explicit and material, not disguised as closure. Ordinary publication to_xml does not automatically equal canonical Source child emission. Existing code itself distinguishes the contracts at `crates/rdocx/src/document.rs:34191` and `crates/rdocx/src/document.rs:34202`. These existing debug checks cannot establish the eventual optimization's complete same-Result/source/namespace/owner reference. Likewise the available tables do not expose every body-child writer extent, property/tab expression, private Field/source/normalization or recipe operation. Proposed genuine duplicate-call and missing-observer sensitivities are future source/runtime obligations, not delivered test outcomes.

## Remaining gates

The bounded existing-window detail can be reconciled into the sole draft. Full B4 still needs complete independent reference agreement, actual missing private-work visibility and source-derived whole-route bounds. Whole B1 complete emission, B2 same-entry cold typed/host custody and first-edit eligibility, broader B3 route/receipt lookup/storage closure, actual note-phase instrumentation, A1 to A14 and original public/held-source controls remain due. Public threshold selection, ordinary installed latency and RSS, formal F298 readiness and applicable provider integration, source implementation/microscope, HLD/API/package/three-host SemVer, hash49, Word/schema/resource and final sprint gates are not supplied here.

The selected sorted raw-key tab reader memo remains selected. Writer decimal caching, whole-byte storage and writer bridges remain unselected. No new public interface, counter shape, optimization or acceptance threshold is approved by this finite review.

END independent bounded review. No implementation or remediation was entered.
