# F-X382, all aspects, pass 1

**Reviewed**: frozen13-file working diff against Base6b0d7f2346e53dc5f8d1e5ddfe6ed77e8bb01b9d,2435 diff lines,2055 additions and123 deletions. Worker branch work/f-x382-codex. Both shared execution rows are in-progress, owner codex. ROSTER SHA256 `5132dd4bdca55e0cefd9e2acd64fb66d1a179302fe6406ddb831aa18d1db3030` and diff SHA256 `bfa22fc5efcae10cfb2b63ba280f89b249b439a714a41b57e519b33aeb207d5f` authenticate, as do all13 current roster members.

**Verdict**: 2 defects, 0 smells, 0 nitpicks.

Worker source paths below identify the frozen worktree. The canonical approved plan, its complete contract and governing Q810/Q811/Q814/Q819/Q820 appends were read. All five changed HLD sections and the actual production/helper consumers were inspected. No product or test changes were made.

## Defects

### D1, installed lifecycle test omits the promised real late refusal

`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x382-codex/crates/rdocx-py/tests/test_core.py:25995`

The four installed nodes exercise empty insertion, a bool-position TypeError, successful insertion, stale destination handle, fresh owners, source preservation and saved/reopened graph. They never construct a valid clean host with the existing late namespace publication refusal or invoke insert_document against it. The TypeError is an early binding refusal and cannot establish the approved installed late-atomicity requirement (`.claude/plans/F-X382-design.md:319`, `:429`). Native E-LATE does prove its separate route, but does not prove Python exception translation or held Python handles after that late Native refusal.

Keep the four same-input nodes and add the actual small qualified late-host subcase within this existing carrier. Require successful initial load/unchanged save/own graph, the existing precise late namespace error on real insertion, unchanged destination bytes/revisions/comments and usable held handles, plus unchanged source. Preserve the current success/no-op/TypeError checks. Execute it against the installed wheel and retain its actual binding provenance. Do not substitute a callback or IO refusal.

### D2, promised shared publisher contexts are absent from the local test matrix

`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x382-codex/crates/rdocx-oxml/src/comments.rs:621`

A382-6 explicitly includes standalone/body/table/header/footer/note/comment publishers, with the lower aggregate as local proof (`.claude/plans/F-X382-design.md:247`, `:275`). The eight data rows only parse/serialize CT_Comments. L-EMISSION directly writes one paragraph inside an explicitly emitted comments root (`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x382-codex/crates/rdocx-oxml/src/comments.rs:862`, `:891`), and L-RESTORE directly calls write_comment. None traverses the actual table, note or header/footer/body publication wrapper, nor a standalone paragraph writer. Thus the aggregate proves the planner under comment/direct-paragraph scope, but not the promised distinct upstream scope installation across those publishers.

These are concrete existing consumers: table cell paragraph forwarding at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x382-codex/crates/rdocx-oxml/src/table.rs:2811`, note forwarding at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x382-codex/crates/rdocx-oxml/src/footnotes.rs:273`, and body forwarding at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x382-codex/crates/rdocx-oxml/src/document.rs:14141`. The changed publication decision now consults their emitted frame context. Add finite subcases using the existing actual publisher interfaces, with genuine enclosing declarations, a qualified hyperlink, preferred/fallback collision and a following sibling scope sentinel. Inspect exact expanded start/end identity and relationship id rather than XML parseability alone. Preserve the ten named memberships and current controls. An explicit source-backed existing-test mapping may discharge an already covered context, but no such mapping is supplied by this freeze. This does not require a new carrier file or public API.

## Smells

0.

## Nitpicks

0.

## Not found

No product correctness, panic or structural defect was established in the bounded implementation. Native declaration closure copies only missing namespace declarations in root order, keeps local precedence and explicit empty default, and leaves semantic root metadata and original models intact. Comment scope overlays the emitted parent through children and close and restores through ordinary guard destruction. Publication lookup searches hyperlink-local declarations then nearest frames, declares genuinely absent preferred names, and avoids inherited/local fallback occupancy. Source-role planning is unchanged.

All three start call sites and all four close paths were checked: mid-run and final mapped closes, preserved records and modeled empty records. Each retains the same GeneratedWordName as its start, without borrowing from the temporary scope snapshot. Existing Field planned emission remains the actual producer. No new public API, trait, generic, module, parser or baseline is introduced. Existing first errors and Native single-commit staging remain in place. The temporary numbering serializer still runs for empty and nonidentity maps. Q819 exact shadow and Q820 alias-only/W2 discriminators are present in the frozen source.

## Evidence and remaining gates

Authenticated the four-member first-source runtime packet, manifest `eecf02a5873fd816a50212ebf3f889c0839bcc2adc04269e3354c3a7803881f6`. Its check exits0. Native has24 inner PASS records and lower has10, each within one successful aggregate test. The qualified predecessor outcomes remain those independently assessed in pass2. New Q819/Q820 assertions were added after this runtime and are uncompiled/unrun here. They receive no inferred execution credit.

Python four local nodes are authored but unrun. Mutation sensitivity, affected current controls, scoped verification/fmt/Clippy/prose/adapters and the full acceptance gates remain open. The two findings above concern absent tests, not merely pending execution. Root must register/adopt remediation and obtain an affected independent successor after fixes. Actual SDK/Word/rendering, complete supported binding/typing/WASM, immutable49hash/seven samples, Source/performance, CI/SemVer/F286 and final integrated verification remain separate unwaived obligations. No compiler, test, runtime, controller, process or held-tree access occurred during this review.
