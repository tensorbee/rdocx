# F-X290 role-cache diagnosis pass 1

## Classification

One confirmed test-expectation defect, zero established production role/cache defects in this bounded diagnosis. The failed assertion forbids retaining entries for an earlier eligibility role. The actual cache contract forbids selecting such an entry under the wrong current role. These are different requirements. The earlier Source2 static review did not identify this incorrect retention expectation. Actual execution supplies the new failure evidence. The completed affected case07 review remains applicable.

No runtime, source repair, compiler, product import, fixture generation or native action was performed here. Only this report and the separately authorized attribution clarification in pass4 were written. Root granted the canonical write lease before either write.

## D1, retention is incorrectly treated as reuse

Immutable source root is `/private/tmp/rdocx-s961-f290-production-preparation-4/final-source`.

At `crates/rdocx-layout/src/engine.rs:18008`, case06 requires every retained entry to have `allow_singleton_script == false` after adding a second paragraph. The following assertion at `:18014` requires the earlier positive block Arc to be absent from the entire retained cache. Neither requirement follows from the adopted cache contract.

The production lookup at `crates/rdocx-layout/src/engine.rs:6518` includes the actual paragraph, width, revision modes, grid and body permission. It compares the singleton role exactly at `:6526`. The current role is independently derived from the actual whole input and owner pointer at `:4837`. A second paragraph makes the singleton source predicate fail at `:11394`, so an earlier true-key entry cannot match the new false-key lookup.

Cache retention deliberately spans multiple compatible paragraph keys. `crates/rdocx-layout/src/engine.rs:3336` compares reusable context, including styles, section geometry, furniture, media and wrapping state, without treating an ordinary body paragraph addition as automatic global eviction. Successful same-context publication keeps prior entries at `:4661` and appends newly prepared entries at `:4688`. The bounded publisher at `:6811` evicts for capacity and then appends at `:6830`. The final font filter at `:4704` removes entries whose contributions are no longer current. It does not remove every key variant that was not used in the most recent layout.

Consequently the old true-key entry and its Arc may remain valid retained history while the current false-key block is built or selected. The Arc's presence is not evidence that it was read. Plan `OPERATIVE_PLAN.md:643`, `:647` and `:668` require whole-input permission in the key, nonreuse under a changed role, old-route output, immutable held results and real reflow. They do not require eviction of every historical positive entry after adding an ordinary owner.

## Actual reached boundary

Evidence root is `/private/tmp/rdocx-s961-f290-production-preparation-4/runs/candidate-controls-4`.

- `RESULT.json`, SHA-256 `e29b46cda529d3ca711e0f7c4061be571cef346d421d8437a07d8d8cd6a29f9f`, records six distinct layout cases passing before case06 failed, with final source guard true. The failed attempt remains failed.
- `case-06.stdout`, SHA-256 `2f529d04052151b0c20a39132dbba65564fb20baef2ccd15aefce976077bb9d5`, records the exact singleton role-edit case and exit 101.
- `case-06.stderr`, SHA-256 `8d3ab7b02f7aed0f025133fddb4912a8181ba7ddb4e15105aa61cbc6378e7c34`, locates the panic at Engine line 18008 and names the all-retained-keys assertion.

Execution therefore completed the genuine positive 7pt setup, actual positive cached block and subsequent cache hit at `crates/rdocx-layout/src/engine.rs:17981` through `:17998`. After the real second paragraph was added, warm output equaled the independent cold output at `:18003`, and every actual nonempty text run had the old 6.38pt size at `:18007`. Those assertions precede the failure. They are positive evidence that this particular role change did not reuse the resized output.

The subsequent Arc assertion, held-output check, owner removal/restoration and entire drawing/old-reflow segment were not reached. The 11 remaining Native cases and downstream lint were not reached. No later behavior is inferred from the source alone.

## The later drawing assertion is a distinct case

The later all-false-key assertion at `crates/rdocx-layout/src/engine.rs:18078` is not independently shown wrong by this failure. Adding the source drawing changes both wrapping/media context. The reusable context explicitly compares wrapping state and images at `:3336`, and a changed base context clears retained paragraphs on successful publication at `:4662`. The drawing paragraph is also traversal-sensitive and takes the owned route at `:6471`. Thus the later assertion can hold because the old context is cleared, potentially with no cached current entry. It is not by itself proof of correct active role selection or reflow.

Its actual geometric, old-size, warm/cold and held assertions must remain. This diagnosis does not relabel that unexecuted segment as passed, delete it, or generalize the first assertion's defect to every cache check.

## Finite correction recommendation

Keep the same frozen inputs, positive activation and real cache hit, warm/cold and old-size outcomes, all held/restoration checks, and genuine drawing/narrowed-band/reflow controls. Do not clear the cache or alter production to make the test's global eviction expectation true.

Replace the two immediate post-neighbor history-absence assertions with evidence about the current lookup: require the current whole-input role to be false, observe a correctly keyed current paragraph producer entry, and use the existing hit/build counters around the changed-input layout to establish that the earlier positive entry was not read. In this bounded fixture there are no prior false-key entries for either current owner. Preserve the existing output equality and old-size assertions as the behavioral discriminator. Retaining the earlier positive Arc is permitted. Later restoration may validly reuse it once the original role returns.

These are test-oracle changes, not permission to weaken key equality, adjust the singleton domain, change output, alter cache budgets or normalize evidence. Their actual source freeze, affected independent review and execution are separate phases owned by Root and the implementer. No repair is made in this review.

## Pins and attribution erratum

The immutable source map remains `61fb89ce6d072b705f12e1a636ace0b019d89f1591ff2935c9993d8c8869b66b`, manifest `94e1bc29470eb64925698bef02439c04bd6968598370c7409aa4eed7fb2265ef` and Engine bytes `c40b4a37c280979c8bdeb9736341f7b5ba9300efcdae5ac0f96903d95dd266a0`. The diagnosis uses their previously authenticated full maps and the actual new raw result. It does not repeat or erase the earlier clean affected case07 review, original predecessor failures or any final native/public/schema/typing/package/WASM/hash/pixel/performance obligations.

At Root's explicit request, pass4's attribution was changed only from `Author: scope_successor_design_review. This reviewer did not implement the repair.` to `Implementation author: scope_successor_design_review. Independent reviewer: cell_picture_review. This reviewer did not implement the repair.` Its verdict, citations, scope and actual completed cutoff are unchanged. Original pass4 SHA-256 is `480bdf51c913e7382e6e5294866a565ee85bbb59c14e921b96d55cf96cf0117a`. Successor pass4 SHA-256 is `26408011994deefc8ecd02a6859e0ae7fe68d45d94afc1cf39a949ab0d77a512`. The exact substitution and original hash are retained here, so the original report bytes remain reconstructible.

This diagnosis ends on report write. Canonical write lease returns to Root.
