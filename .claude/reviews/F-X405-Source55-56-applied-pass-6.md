# F-X405, Source55 and Source56 applied review, pass 6

**Reviewed**: Four existing Native Rust files. Source55 semantic diff2131 lines,570 additions and228 removals, followed by its separately preserved scoped-format epoch. Source56 changes one new test error extraction in Field. This is an independent affected-graph review against canonical1749166Bcec1 and the adopted Q1810/Q1815/D4/Q1829 shared mechanism, including Q1977/Q1979/Q1980.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. No remediation performed.

## Defects

### D1, nested comments writer matches an already unwrapped parent as Option

`crates/rdocx/src/field.rs:7287`

The outer match at7284 binds Some(capture) to an actual borrowed ParseCaptureWork at7285. The nested writer match at7287 nevertheless matches that reference against Some and None at7288 and7289. These patterns require an Option and do not type-check. Both Native library and library-test targets fail to compile, so none of the new runtime families can qualify.

This is one source defect with four actual E0308 emissions, not four independent policy failures. The separately executing author CHECK ended101: owned99171 personally waitedf623b8, Cargo80909,11.820 seconds, four qualified guards and no Rust warning diagnostics. I read the complete raw stderr and authenticated all20 sealed execution members, manifest SHA-256 `63f99819a5c7c55eba0594f3223aa151c77af93861ecccd48e052f700bd50e9b`. Evidence is `.claude/scratch/F-X405-Source56-check1-20261202/EXECUTION1/CHECK.stderr` and AUTHOR-OWNER-WAIT.json. Those are the executing author's waits, not this reviewer's execution.

Repair the Some branch with its already bound actual parent, preserving the existing one comments write, note-ID patch and contextual read in that order. The ordinary None branch must retain its ordinary write/read behavior. No fresh parent, new parser, new API or additional invocation is warranted. A separately frozen repair and affected review/qualification are required.

## Smells

0.

## Nitpicks

0.

## Authentication and preservation

Read both HANDOVER files first. Source55 all72 members authenticate against manifest `dc99a907318f74c87c7b2030ae57a6b1584011be9d215617d5d78b899c1df909`. Source56 all17 authenticate against `0743dece19e2fe5cd1a00a8300dec796e377c5ab5ab0f21be542aae45b895ada`. Current worker tracked7563/source355 membership, complete bytes, index and filesystem modes, config30 and HLD5 match the Source56 maps. Canonical plan SHA-256 is `cec1dda213b83058e63a2de9a5c39cff65638fe4a445dcb20b73cbb6724484e0`.

Independently reconstructed all four semantic, all four format and all four full diffs forward, and their inverses, against the complete archived images. Source56's exact extraction patch joins the Source55 final Field image. All164 recorded final-call expressions match their actual Source55 source extents. A first comparison against current Source56 correctly stopped at the changed test expression, then the complete comparison used the declared Source55 after-images. No source correction or evidence rebinding followed from that documentary check.

Source55's formatter receipt records pinned edition2024 rustfmt on exactly the four owned files,57070/wait6f7aef/0, empty logs. This is formatting/parse evidence, not type correctness. The separate compiler failure above demonstrates that distinction. Current final Field is1925452B SHA5dee54621b91191eb574da7f3144b4dadd20a099290b4bc6dbcfdf72d52c4132, with Native document bb0dad06, comments4f6a5cd1 and building block2e12f7a9 unchanged from Source55.

## Affected graph assessed

- Effective explicit or actual Template parent selection is at `crates/rdocx/src/field.rs:6155` and`:6684`. Prefix identity construction stays before the one original ZIP reader. Non-template contextual reading at6708 retains UNBOUNDED and the old invalid-fragment mapping at6716. Source-based admission retains its actual operation and parsed instance. No imported ZIP bytes, completed model or derived XML renews Body allowance.
- Read the complete semantic diff and the finite15 signatures/caller dispositions. Selected dependency pruning, comments/notes, model rewrites, selected-owner closure, identity edits, copied stories, suffix processing and typed extraction forward the effective parent. The lexical edit scanners and unwrap offsets remain separate from actual namespace emission. The Option-returning equivalent-leaf fallback still declines locally while the enclosing import final refusal gate prevents successful acceptance of sticky refusal.
- The actual f276 pending BytesStart producer is `crates/rdocx/src/field.rs:13211`. Its admitted declaration supplies the real emitted prefix, including on no-edit/discarded attempts. The Source branch at13256 calls the existing substantive operation wrapper, whose actual preflight/membership/reservation precedes declaration production at `crates/rdocx-oxml/src/document.rs:8453`. It preserves source identity/maps and the no-edit original source return, without plain-byte Source promotion.
- The contextual validator and distinct section paragraph wrapper charge their actual pending starts, while the shared extraction algorithm keeps its old cursor/item/section errors and ordinary compatibility path. Content factory acquisition is before its validator and staging clone, supplied parents are borrowed, range factory acquisition is from the original Document, and success finishes only actual independent roots. Intermediate Template Source and Bytes factories retain their existing operation parent.
- `crates/rdocx/src/building_block.rs:647` keeps checked entry before ORIGINAL self Staging acquisition and clone. The same parent crosses preparation, glossary parsing, closure, wrapper, recursive omission, body extraction and inherited factory. It finishes at686. The distinct replacement sibling and its ordinary wrapper remain named unimplemented caller debt, not newly certified roots.
- Recursive main/note omission forwards mandatory capture through its existing setter. `crates/rdocx/src/document.rs:19922` obtains the actual Source writer's Body borrow before moving its tuple. Source finish remains distinct from numeric root finish.
- Both actual Raw importer note publishers forward capture. `crates/rdocx/src/document.rs:46467` contextualizes the preexisting replacement reader, preserves append's lexical splice and checks sticky refusal before the package install at46480. Missing-part/type/owner errors retain their earlier positions. Source repeat/finish/related-source publication remains the existing separate branch.
- Source56's `let Err(error) = SAME_CALL else panic` at `crates/rdocx/src/field.rs:32999` fixes Q1984 without requiring Debug for ScopedWordSource. Its actual operands, one call, ZIP mapping and custody/status/finish assertions remain exact. It does not fix D1.

No additional correctness, ownership, namespace preservation, error-order or structural finding was established in this bounded graph. This does not certify callers explicitly left for later implementation.

## Test assessment and limits

Read all seven new families: glossary prefix collision/unknown attributes/refusal, Raw body and section bytes/old missing-section priority, first contextual factory validator, Raw note append/replace/refused install/missing part, cumulative companion paid prefix, Source wrapper identity/no-edit/foreign-owner/refusal, and ZIP-error custody. The companion arithmetic is independently specified: original290 plus captured namespace28 gives318 input,39432 work,1229 actual32-byte header writes leave104, one74-byte declaration fits and the next refuses. No observed counter is used to select those counts. Source and byte paths have distinct genuine controls rather than fabricated Source authority. The two old scoped omission fixtures now move genuine original work into the actual operation, retaining their old expected results/refusal tails.

All seven new bodies are UNRUN. CHECK101 is a compile frontier, not semantic RED. Existing Source54 qualification retains its own epoch. Three-factory original input roster, six negative roster fixtures, independent fragment entry roots, explicit ordinary import/rich None migrations, broader Q1829 cohorts, provider/input observations, HLD/API/SemVer and whole LOCAL/final gates remain acknowledged pending work. No missing future cohort is counted again as a defect here.

This reviewer changed only this report. No source, progress, status, plan, formatter, compiler, runtime, target, executable, process probe or controller action. Review phase END.
