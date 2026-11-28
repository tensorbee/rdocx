# F391 cumulative working microscope pass 1

Defects: 1, test preservation oracle. Smells: 0. Nitpicks: 0. No additional production defect found. This pass is not clean until D1 is closed.

## Frozen scope and method

Reviewed the complete F391 implementation against Base `970c4d4e6de524191af0191af0ee66369a282961`, the approved sole plan, all five HLD impacts and the actual consumer paths. Worker branch is `work/f-x391-codex`, with the expected eight owned modified paths and no dependency change. The observed cumulative diff covers comparison.rs, revision.rs, the sole plan and HLD03/04/10/12/14, with 2491 insertions and 43 deletions. No source, test, plan, scratch, Git, compiler, target, executable or UI operation was performed by this review.

The governing freeze is Source6 manifest `3a62468ec67ae4e4e03406187478363ce6faedbd4d465e5a8cf286b658003b82`, all eleven payloads independently authenticated. Full comparison is `8c8142f418b32e16a46f248d6d517754f0b25600ccf14da76f5582afa64df163`. Full revision remains `39045041e2b72b02b78d8ebd45cd9c6c7d2af410ceb0c6cd995c41f336456423`. Source6's entire comparison production prefix is byte-exact Source4. Source4 supplies the immutable full revision and original product/HLD before and after images. Source5 supplies the remaining tests and testing-HLD amendment. Later mutation preparations or successor edits are outside this verdict.

This cumulative assessment consumes the prior source component, baseline, remaining-source and actual-runtime reviews, but also traces the whole resulting product logic and its shared callers. Production is not approved merely because earlier component reports were clean. Source line citations below refer to Source6 comparison and unchanged Source4 revision after-images in the worker's authenticated packets.

## D1, Q1252: unsafe preservation test accepts a refusal where its baseline actually succeeds

`ordinary_note_source_grammar_near_twins_keep_existing_owners` treats an atomic final-paragraph refusal as an acceptable outcome for any of its sixteen cases (`crates/rdocx/src/comparison.rs:33331`, `comparison.rs:33339`). The alternate successful branch requires Ok2 and retained owner/payload, but the Err branch does not record a failure if either permitted error string is present.

The governing policy leaves unsupported grammar on its existing route, including its current error or successful result (`.claude/plans/F-X391-design.md:69`). For these exact sixteen inputs the result is not unknown: authenticated OLD Native2 records Ok(2) for all sixteen, from `F-X391-old-native2-results-20261128/BODY2.stderr:231` through `BODY2.stderr:3696`. Actual fixed Native3 also returns Ok2 for all sixteen. A future regression that returns an atomic final-mark error instead would therefore pass this preservation test despite changing the established ordinary success behavior.

Pin these exact qualified cases to their independently observed Ok2 contract. Preserve actual Err/atomicity capture for diagnosis, but mark such an unexpected refusal as failed. Keep the genuine separate later-header refusal test and unsupported-input policies intact. This is a test-contract gap, not evidence that current production returned a wrong result. The observed fixed GREEN remains genuine. No product narrowing, new refusal or expectation derived from the implementation is requested.

## Correctness, source ownership and OOXML

The full closed grammar is implemented in revision.rs:1729. It obtains the exact physical owner, validates every element, expanded attribute and inter-element gap, and classifies only the enumerated owner/paragraph/property/revision/run/scalar roles. Actual inherited and local namespace declarations are decoded by the existing XmlTree context mechanism, rather than inferred from prefix spelling (`revision.rs:1628`, `revision.rs:4887`). Duplicate expanded attributes decline the optional proof. Passive hexadecimal metadata, actual Word/w14/w16du namespaces, content direction, scalar event forms and property sequence remain explicit. Unknown children, opaque gaps, foreign attributes, ranges, Field/hyperlink/control/drawing payload and unsupported properties do not become whole-owner authority.

M requires a real same-direction paragraph mark in every paragraph. N requires one paragraph, a nonempty tracked wrapper set and one actual first substantive marker run. Physical mark/content revision occurrences retain their own ranges and metadata. Equal ids do not combine them. Empty/untracked shells do not reconstruct prior history. No new parser, persistent metadata, public API, trait, module or generic framework was added.

The comparison consumer at comparison.rs:5768 retains the actual note Arc and owner span. It excludes every positively bound marked owner independently of selection. The reference census at comparison.rs:5729 sees qualified references in all discovered story source, including opaque positions and excluded note/endnote sites. Its exact agreement with admitted sites is required, with at most one reference. Foreign lookalikes do not become anchors. Actual reference ancestry must reach the containing paragraph through same-direction modeled revision wrappers, each with real metadata (`revision.rs:1672`). Complete scope matching covers each note and reference occurrence, not a grouped id, author or date heuristic.

The census and reference-part trees borrow actual package bytes. Namespace/attribute/gap scans, tree construction, reference vectors, metadata cloning and owner Arc retention are real additional work. The code supplies no new Source capability, decoder bypass, quota or numerical resource claim. Operation-local proof is rebuilt for each action after publication or reopen. No new unsafe code or untrusted-input panic was identified. Internal indexing and unwraps are reached through the existing parsed-tree parent/child invariants and admitted role checks.

## Transactions, publication, counts and shared consumers

All existing public selectors feed the same resolver. Existing preparation, custody and pending validation remain first. Ordinary discovery is captured as a Result, with new errors deferred until the unchanged main renderer succeeds (`revision.rs:629`, `revision.rs:688`). None for an unsupported shape retains the ordinary renderer and final-paragraph protection. Native document/lower readers and Python/CLI public signatures are unchanged.

The combined remover at comparison.rs:5878 validates current Arc identity, bytes, part and owner range for ordinary proof. Marked and ordinary owners form one sorted disjoint batch in the same original note coordinate system. Counts are actual qualified removed revision elements. One removal publication maps retained roots before reverse byte edits and actual retained-link cleanup. Body wrappers are counted by their real renderer, not once per owner proof. Checked arithmetic preserves physical counts even when numeric revision ids repeat.

Related stories render before the final removed-reference validation (`comparison.rs:5975`, `revision.rs:804`). Existing pending-work, comments, reopen and sole final document commit retain immediate-input atomicity. A later failure cannot undo an earlier separately committed action. Settlement changes part absence only through actual ordinary_owner_removed (`comparison.rs:6497`, `comparison.rs:6551`). The Boolean is operation-local retention policy, not original creation or P/D/O provenance. Without ordinary removal, marked-only removal and all-normal pending/endpoint lifetime stay on their prior rules. Legacy unbound B/N markers cannot acquire positive owner authority.

The same shared resolver still serves Native, Python and CLI. Installed caller, held/fresh binding and final CLI output qualification remain due, rather than being inferred from source callability. Original F28745A/14G, Q28/Q29/Q-S961-02 and native obligations are preserved. Existing marked-only proof is separate from ordinary grammar and no marker token is synthesized to authorize ordinary removal.

## Actual evidence and source applicability

The authenticated OLD epoch remains actual six removing-choice RED with six retaining successes and sixteen unsafe successes. Constructed native-shaped metadata is not the original contributor package or a native deletion observation.

Actual fixed Native3 manifest `a6ff0a9f824c8a3dabbc194407c6bd196a30193430e474e37ce4e99b2ab2161d` supplies thirteen direct zero exits and six complete bodies. Its primary twelve cases repair all six removing choices with physical M3/N2 counts and independent exact owner-local text/styles. Unsafe sixteen actually remain Ok2. Seven selector cases, eight partial steps, inclusive dates, duplicate ids and no-match bytes pass. Mixed retirement preserves five genuine Field publication roots and graph custody. Orphan P01/P10 preserves the ordinary incoming part. Existing marked-only control passes. Those outcomes are consumed under exact production/function applicability, not a new replay or a claim that every final oracle ran.

Actual remaining Native4 manifest `11bfc66f2b30d7680f60b1f782651c4b13c51706c79295533460ff168327e514` is separately qualified in runtime pass1. Its eight passing bodies establish private grammar28, public reference6, ancestry3, actual later-header error atomicity, N-lost unselected exclusion, companions, four independent first/eight second destinations and expanded mixed revision300 lifetime. Grammar28 remains private qualifier evidence. The source5 legacy adjacency premise failure remains preserved and grants no public outcome credit.

Source6 corrects only that physical adjacency and three unused names. Actual Native5 manifest `29e2a148befe5f970e5cf76504b7afed3f7e6c2fb5e1a9dd39bd761f3fa5ace0` has all 37 members authenticated, three joined direct zero exits, exact 239 PRE/POST guards and no compiler diagnostics. Its actual body reaches referenceSome2 while ownerNone remains true, excludes ordinary proof, resolves two and retains baseline payload after save/reopen (`F-X391-Q1250-Q1251-native5-results-20261128/BODY1.stderr:247`). The exact test has one-pass/zero-fail footer. Q1250 and Q1251 are therefore source/runtime-qualified. Other eight Native4 bodies retain applicability, without a new nineteen-body replay.

The Q1247 escape/false-reporting diagnosis is refuted. Actual immutable AST constants and all six original qualification flags were correct. Preserve the prior failed interpretation and its explicit erratum, with no reporting repair or replay credit.

## Contract, HLD and remaining obligations

All five required HLD files describe the chosen ordinary/marked boundary, actual physical source identity, original-coordinate publication, selectors, operation-local retention and pending native/public/final riders. The testing HLD distinguishes private grammar input from public admission. No second plan or tracker is introduced. A1/A2/A4/A5/A6/A7/A9/A10/A11 have bounded local source and actual consumer evidence as described above. A3/A8 remain limited by original-contributor and actual native identities. A12 retains the complete original marked-family obligations rather than being discharged by one control.

The new local evidence does not complete named meaningful mutants, scoped strict checks, installed Python/CLI/typing union, original contributor/deletion/repaired Word/SDK, full F287 controls or final hash/sample/SemVer/resource/compatibility/CI gates. No full-feature completion, provider prefix or native oracle approval is granted. D1 must be resolved before a zero-finding working microscope can be recorded. No implementation remediation occurred in this pass.

END. Review-only lease released.
