# F-X358, Source16 applied parser repair, pass 15

**Reviewed**: Full Source16 change to existing lower text.rs, its two parsed Field display producers, shared base-fragment helper, actual physical association path and all revised/new tests. Reviewer `/root/f358_required_targets_contract` is independent of author Retire. Read the source packet HANDOVER first and the governing Q2011 contract.

**Verdict**: 2 defects, 0 smells, 0 nitpicks. Both findings concern actual work introduced or inherited by the repaired paths. No source or runtime was changed by this audit.

## Evidence and scope

Authenticated all36 packet members under manifest6b0f50f2afea0fce8326b9818e0df6a52995d43ef65739ee2177df93a38cf606. Independently applied the semantic and format deltas in memory to their complete retained images, then both inverse deltas. Every equation recovered its expected image. The current worker text is exactly the packet after image, 3021183 bytes, SHA-256 c15e716a325d17254c5e74fffc1409e2a724620fe6f255ec7c9c6be1b710d9b8. No patch was applied to a worktree.

Governing canonical Q2011 is1559449Bad7ec275082d80613fba029f6d7b9e7c0f9083d4f8953efdfefc4f94ee42b22b, retaining the prior c6c138 prefix. Its Source15 actual Simple missing-target failure and independent cause report remain historical. Source16 compilation and all new/revised test bodies are unrun.

The shared helper consumes actual Ruby base run slices with the existing iterative Field leaf walk. Nested bases and stored Field leaves contribute, rt does not. The Simple path retains its old raw scanner outside the actual Ruby branch and associates that branch with the already parsed run using the existing physical metadata reader, a matching physical span, actual source identity and captured original bytes. The Complex path uses an owned aggregate fragment and preserves borrowed scalar, deleted-text and page/column spellings. The inventory, required-only batch vector, known-target borrow, installer, scalar-equality selector and core metadata reader are unchanged.

## Defects

### D1, physical Ruby lookup restarts its full association scan for every owner

`crates/rdocx-oxml/src/text.rs:18868`
`crates/rdocx-oxml/src/text.rs:21861`

The new Simple raw-display branch performs ruby_sources.iter().find from the beginning for every qualified raw Ruby event. The vector is produced in physical source order. For a valid run containing R typed Ruby owners, the lookups inspect1+2+...+R records even though each source association is needed only once. Unsupported or foreign raw owners can add further unsuccessful full scans. This is quadratic metadata matching rather than the disclosed additional physical read and actual fragment work.

The existing Complex result path uses the same restarted search over run_ruby_sources for every current Ruby Result. That is the same association invariant in the other actual publisher and must be included in the repair closure. The new two-root test proves order/identity but cannot distinguish a restarted scan from a consuming physical association schedule.

Use the actual ordered physical metadata once, with a monotonic checked cursor or an equivalently bounded existing lookup. Preserve exact typed slot and physical span checks, raw/unsupported gaps, actual source identity and captured-byte comparison. Do not replace them with text equality or a guessed ordinal. Require an actual deterministic work discriminator covering multiple real roots and raw/unsupported gaps, with both producers accounted. This is a source-derived operation count, not a measured timing claim.

### D2, Complex projection materializes Ruby display even when no result consumes it

`crates/rdocx-oxml/src/text.rs:21838`
`crates/rdocx-oxml/src/text.rs:29473`
`crates/rdocx-oxml/src/text.rs:21550`

ComplexFieldEvent::Result now constructs Cow::Owned(field_ruby_base_display(ruby)) before checking whether any actual enclosing Field is in its result phase. The checks of stack and separate_run happen afterward at lines21846 and21857. Consequently an ordinary fieldless Ruby incurs a complete base traversal and owned joined string which is immediately discarded. A Ruby encountered only in an instruction phase also has no separated result consumer but still incurs that work.

This is an actual dispatch path. The ordinary paragraph parser retains its raw run at line28892 and unconditionally calls project_complex_fields at line29473. That function starts with an empty Field stack and processes the raw runs at line21664. Its event reader emits a typed Ruby Result. The qualified Ruby-line producer also calls the same projection at line21550, so nested fieldless Ruby lines can repeatedly materialize the display of deeper bases during parsing. This is not a speculative future caller.

Gate aggregate construction on an actual separated Field consumer while preserving source event processing, existing raw/typed correspondence and real cached physical-run collection. Only the aggregate fragment and its work should be lazy. Retain valid Field-result positives and show that real fieldless and instruction-only cases do not perform the new joined-cache display allocation. Use existing actual work observations where applicable. Do not suppress genuine result work, change Field phase selection or treat an unused aggregate as new input.

## Tests assessed

The exact previously failed mixed fixture is preserved and strengthened with initial both-form cached_result and retained typed-base checks. Its original coordinate, lock, current mutation and custody tails remain. The new both-form/prefix family checks two physical Ruby roots, nested base order, rt exclusion, locally shadowed foreign and unsupported raw Ruby, genuine source-equivalent targets and real scalar override suppression. The empty-base/raw-spelling family retains independently specified Simple deletion and Complex special-break behavior. The property-read control checks that physical metadata and display do not reparse Ruby properties.

These are meaningful functional contrasts. They remain unrun and do not currently reject either work defect above. Existing ordered bookmark cases remain separate required partners. No old passing test or actual Source15 failure was rewritten as Source16 execution evidence.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Not found and limits

No additional functional defect found in base-only fragment semantics, actual typed-versus-raw association, prefix handling, source identity comparison, preserved raw spellings, aggregate ownership, explicit lock behavior, current scalar suppression or retained old fixture assertions. No new public API, type, module, allowance or Source permission was introduced by this cohort. Its actual extra Simple metadata pass and transient storage remain disclosed costs, with final timing and peak measurements still due.

Only this review record was written. No product, progress, plan or state was changed. No formatter, Cargo, test runtime or process probe was run, and no held worktree was accessed. Review END.
