# F-X382 contract review pass 1

**Mode**: independent design contract review
**Verdict**: 0 defects, 0 smells, 0 nitpicks
**Recommendation**: contract ready for INT approval

Reviewed the entire current sole plan `.claude/plans/F-X382-design.md`, SHA256 `5e4a50eafb9b4bd61c75e27242a5e0eed012662a5b44936aa625ea9cc7e1472f`, registered Q125 and the entire independent escalation `.claude/reviews/F-X348-copied-fixture-escalation-pass-1.md`, SHA256 `0924072df9eeb5bd957262aecee587bcf7047f50518d3d155ce0304f44dda16f`. I authored neither this plan nor a product fix. All five product preparation pins match canonical source. F382 remains pending at `docs/sprints/CURRENT_SPRINT.md:122` and `docs/sprints/BACKLOG.md:982`.

Applied canonical workflow acceptance/composition requirements, design closure and risk routing. This is a static contract assessment. No product/source grant, observed namespace RED, fixture admission or runtime acceptance follows.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Contract assessment

The mechanism addresses the two distinct current entry-lifetime seams. Native import clones the selected CT_Comment at `crates/rdocx/src/comments.rs:1252` and extends only the entry vector at `crates/rdocx/src/comments.rs:1261`. Independently, `crates/rdocx/src/field.rs:6996` creates a fresh temporary CT_Comments, serializes, patches and reparses each selected imported comment even when its numbering map is empty. Source root attributes live separately at `crates/rdocx-oxml/src/comments.rs:35`, are captured at `crates/rdocx-oxml/src/comments.rs:93` and are emitted only from that model's root at `crates/rdocx-oxml/src/comments.rs:253`. Closing declarations on the actual transported entry, rather than only on the eventual destination root, reaches both seams.

The helper contract at `.claude/plans/F-X382-design.md:59` copies only actual namespace declarations missing from the entry's own start. Entry-local declarations win, descendants retain their own overrides, and semantic root attributes/children are excluded. The absent-source-default rule at `.claude/plans/F-X382-design.md:74` explicitly retains empty default scope against a host default, preserving unprefixed opaque children. All inherited aliases and QName-valued opaque dependencies remain available without attributing semantic authority to a prefix spelling. This is bounded declaration closure on selected transfer, not a global parse normalization or wholesale root-metadata move. Existing fixed w/w14 refusals remain required, rather than being bypassed to admit a foreign fixed writer prefix.

The additional actual comment scope at `.claude/plans/F-X382-design.md:104` uses an existing concrete guard. `emitted_binding_scope` at `crates/rdocx-oxml/src/text.rs:411` overlays a child on its parent, while `emitted_root_binding_scope` at `crates/rdocx-oxml/src/text.rs:425` replaces an unrelated part. Scope restoration is concrete in `RootBindingScope::drop` at `crates/rdocx-oxml/src/text.rs:566`. Installing the child frame from the actual preserved comment start at `crates/rdocx-oxml/src/comments.rs:503` makes its declarations available to paragraph/raw writers until the matching close. Source context is not fabricated from a presumed root declaration.

Publication name planning at `.claude/plans/F-X382-design.md:117` correctly distinguishes effective emitted scope from the unchanged Source-role contract. The existing frame chain is represented at `crates/rdocx-oxml/src/text.rs:387` and retained by EmittedBindingSnapshot at `crates/rdocx-oxml/src/text.rs:502`. The proposed bounded lookup must reflect actual nearest frames and local declarations, including inherited fallback occupancy, rather than use a conventional-prefix assumption. Its generated preferred/fallback names borrow live inputs or fixed literals, without returning references to a temporary flattened vector. Default namespace cannot qualify a relationship attribute.

The current Publication branch assumes an absent hyperlink-local preferred declaration requires no emitted declaration at `crates/rdocx-oxml/src/text.rs:30142`. The actual hyperlink writer emits its relationship attribute at `crates/rdocx-oxml/src/text.rs:30025`. The replacement contract distinguishes bound-correct, absent and bound-foreign preferred names, and checks occupied inherited/local fallback names. It preserves foreign/alias payload while emitting qualified generated names. Existing parsing remains namespace-aware at `crates/rdocx-oxml/src/text.rs:29690` and `crates/rdocx-oxml/src/text.rs:29712`, without a local-name escape hatch.

Stable closing names are fully specified. All three actual start-call sites are covered: paragraph nonempty ranges at `crates/rdocx-oxml/src/text.rs:22545`, preserved/collapsed records at `crates/rdocx-oxml/src/text.rs:29923`, and empty links at `crates/rdocx-oxml/src/text.rs:31220`. Existing mid-run and final paragraph closes recompute names at `crates/rdocx-oxml/src/text.rs:22490` and `crates/rdocx-oxml/src/text.rs:22786`. Record and empty closes do likewise at `crates/rdocx-oxml/src/text.rs:29942` and `crates/rdocx-oxml/src/text.rs:31235`. Retaining the actual Copy GeneratedWordName from start through close at `.claude/plans/F-X382-design.md:135` resolves the self-introduced-scope ambiguity for ordinary and FieldXmlEmission branches alike. The plan explicitly excludes stale hyperlink_qname/safe_hyperlink_prefix recomputation for already opened links.

Source roles and resource work remain explicit acceptance, rather than being waived by namespace correctness. The Source planner and collapsed-source estimator remain unchanged. Existing scoped comment producers invoke the shared writer with actual operation-owned output leases at `crates/rdocx-oxml/src/document.rs:7095` and `crates/rdocx-oxml/src/document.rs:7222`. From-read production requires an actual successful comments read at `crates/rdocx-oxml/src/document.rs:7177`. The plan's accounting clause at `.claude/plans/F-X382-design.md:203` requires actual added declaration copies/growth to be covered by existing checked admission/retention/output reservations, with a bounded local charge correction if needed. It grants no allowance, role, credit or second certifying parser. Actual accounting and compiler/lifetime qualification remain implementation evidence to earn, not completed facts.

Consumer and lifecycle coverage includes entry transfer, whole-model edits, actual temporary serialization, ordinary/scoped/final comments, General, installed Python, rich independent/combined/nested fragments and real template Some/Bytes paths. Shared paragraph writers are explicitly included rather than being inferred from comment success. Existing ordinary map/graph/cardinality, owning relationship authority, callback/source order, first errors and outer candidate/reopen/single publication remain binding. F378 roster/maps, F380 style/list work, F381 modern metadata and F348 anchor selection are separate owners. No new public or Source API, shipping file, framework, trait or speculative copier is proposed.

The Native matrix at `.claude/plans/F-X382-design.md:256` has exactly24named rows. The lower matrix at `.claude/plans/F-X382-design.md:274` has exactly10named rows, with explicit missing/prebound/foreign preferred names, occupied fallback suffixes, actual comment/shared paragraph publishers, zero/nonempty/preserved records, ordinary/Field emission and Err/unwind restoration subcases. The Native matrix adds valid inherited/local partners, aliases/shadows/foreign controls, root-versus-entry opaque ownership, populated host scopes, actual empty/nonidentity numbering maps, repeated consumers, both template paths, public repeat modes and first/late/refusal/held/unrelated state. Installed Python remains a separate actual same-input acceptance path.

Raw intermediate witnesses at `.claude/plans/F-X382-design.md:285` are tied to actual produced buffers before/after the existing numbering patch and to actual typed/expanded-name/own-edge observations. The bounded optional cfg(test) recorder retains only existing produced bytes, is disabled before cloning on other calls, and requires recorder-off/on Result/state agreement. This avoids treating a reconstructed model or final absence as proof of intermediate bytes. The required inherited-root discriminator remains in place beside a genuinely qualified locally closed positive. Setup, type or preflight failure cannot be counted as namespace semantic RED.

## Evidence limits and remaining gates

Both historical F348 attempts remain unqualified. Base5 observed expected copied-comment labels/order followed by a missing recognized qualified Relationship ID, without retained saved comment XML. Literal attribute removal, unbound spelling and the exact intermediate failure were not observed. The plan preserves that distinction at `.claude/plans/F-X382-design.md:29`. F348's separately authorized local-closure isolation is neither product repair nor F382 root-only acceptance.

This review supports contract approval only. Actual canonical predecessor admission/raw-model divergence, fixed10lower/24Native rows, installed Python, Source/accounting bounds, meaningful compiled source-restored mutants, scoped HLD checks and independent clean implementation microscope remain pending. Original schema/Word, Source/Field/resource/performance, hash49/seven samples, bindings/typing/WASM, CI/SemVer/F286 and final sprint gates remain due. No provider completion is inferred.

Only this review report was written. No Source, plan, scratch, shared status, historical evidence or other file changed. No live F348 worker or target was accessed. No imports, scripts, tests, probes, Cargo, policy suite, formatter, cleanup, commit or remediation ran. Review pass ended.
