# F-X295 observer-wrapper source escalation, pass 1

Read-only source diagnosis after actual continuation5 strict Clippy101. This
confirms the two reported wrapper issues and checks the same invariant across
the25 immediately invoked observer-result closures introduced by F295. It is
not a new whole implementation audit or a verdict on the author's moving repair.

## Actual input and result

The actual strict-Clippy stderr SHA256 is
`aed8b3e1143f3f59e5d3c5126a8b65313ead91bd0b443c1267fb57714b6218b0`.
It reports redundant_closure_call at Native document.rs23818 and25423. It is a
real lint failure, not semantic RED or a product runtime failure.

Native source is bound to the retained post-format document.rs SHA256
`b6b8f9493b06e39e3f09d8068fb746c920590c0dc033e55cbf3ec639a37a55de`
at `/private/tmp/rdocx-s961-f295-local-preparation-3/local-1/post-format-source/`.
This is the actual continuation5 Native input before the new author repair.
Word OXML uses the retained first lint repair AFTER-document.rs SHA256
`c46f2f924bd5c2160da1a01a7b2e5d8e6c8dc8057abddb1e05d507c279243ef3`.
Other cited owners use the exact retained post-format sources. The introduced
wrapper roster is traced from P3 DIFF.patch SHA256
`866405bf56571e48f67117f0d2ef8501cef6eacfaee4fedfb97bdcb5830060a0`.

## Two reported redundant wrappers confirmed

`crates/rdocx/src/document.rs:23818` wraps cell_count_in_cell's scalar sum.
There is no outer return or question-mark propagation in that body. A plain
result block can retain the actual extent update and original legacy-step
increment, the same recursive calls and sum, followed by exactly the existing
leave_native_work(5, observation, true) and result. No observer, recursive work,
first-error/refusal policy or count predicate needs removal.

`crates/rdocx/src/document.rs:25423` wraps one complete Self construction in
clone_for_staging. Its body has no outer return or question-mark propagation.
Direct let result = Self retains the same field expression/order, package/model/
Field/source/cache carry and intentional layout-cache resets. Keep observation
entry before that construction and the same completion afterward. Do not
collapse it into an early function return that bypasses completion. Panic
behavior remains the same unfinished-observation behavior, not a new catch.

These are the only two of the25 new immediate result closures without a genuine
outer early-exit boundary. This is source diagnosis, not a guarantee of future
strict lint0 or a new approval of the author's exact replacement bytes.

## Remaining23 boundaries must remain substantive

The observer pattern enters a row, evaluates the original operation, records
success/failure/completion, and returns the actual result. A direct question
mark or unlabelled return in a plain block would instead exit the enclosing
function before leave_* executes. That would turn genuine failure/early success
into unfinished diagnostic work and change promised counted outcomes. Do not
remove these wrappers merely to match the two scalar/constructor repairs.

| Retained owner and closure start | Concrete early-exit witness |
|---|---|
| oxml-opc/content_types.rs:105 | parse_content_type_entry and reader skip use ?, reader error returns Err |
| oxml-opc/package.rs:400 | pre-index/archive/entry/metadata errors propagate and explicit limit/duplicate errors return |
| oxml-opc/package.rs:439 | real per-entry archive/read errors use ?, directory returns Ok before subsequent body work |
| oxml-opc/package.rs:642 | zip_entries, entry_result and finish propagate ? |
| oxml-opc/package.rs:655 | zip.start_file and actual write result propagate ? before per-entry completion |
| oxml-opc/relationship.rs:167 | actual namespace/relationship parsing uses ? and duplicates return Err |
| rdocx-oxml/document.rs:14102 | admit_word_source uses ? before outer parse-row completion |
| rdocx-oxml/document.rs:14129 | actual root/body readers and qualified ownership use ?/return Err |
| rdocx-oxml/document.rs:14368 | writer/result assembly uses ? and frame-tail path returns Ok early |
| rdocx-oxml/document.rs:14415 | resource limits, binding scope and event/payload writes use ? |
| rdocx-oxml/styles.rs:1706 | actual qualified property/capture/typed parsing uses ? |
| rdocx/document.rs:15591 | section-properties qualification uses ? |
| rdocx/document.rs:19554 | real owner scanner read error returns Err, qualified paths use ? |
| rdocx/document.rs:23346 | actual body/item/owner reads and required joins use ?, unsupported container returns Err |
| rdocx/document.rs:23662 | take_cell returns a found nested mutable cell from inside the loop |
| rpptx-oxml/notes_parts.rs:207 | actual root parse and required cSld use ? |
| rpptx-oxml/notes_parts.rs:276 | actual root, required cSld and color map use ? |
| rpptx-oxml/notes_parts.rs:333 | actual root, required cSld and color map use ? |
| rpptx-oxml/notes_parts.rs:385 | root reader uses ?, rejects/returns parsed root early |
| rpptx-oxml/slide_parts.rs:534 | actual root and required cSld use ? |
| rpptx-oxml/slide_parts.rs:1043 | actual layout root and required cSld use ? |
| rpptx-oxml/slide_parts.rs:1131 | actual master root, required cSld/color map use ? |
| rpptx-oxml/slide_parts.rs:1475 | qualified root parser uses ? and explicit early returns |

The counts are OPC6, Word OXML5, Native6 and PPT OXML8. Only the two Native
sites above are redundant. Existing then/map/with callbacks are not immediate
observer wrappers and are not candidates for mechanical deletion. Preexisting
unrelated closures are outside this diagnosis. No additional same-class source
issue was found in the remaining23 boundaries.

## Concrete successor checks communicated to the sole author

1. Exact inverse must recover retained Native b6b8 except the two immediate
   invocation delimiters. Leave all original control bodies, clone fields,
   receiver/private source facts, cfgs, observer entry/extent/completion and
   other23 wrappers exact. Ordinary return/borrow/capture behavior stays fixed.
2. Bind current source map and actual no-op/changed formatter receipt to the
   successor honestly. No old check or runtime is relabelled as a new artifact.
3. Affected strict Clippy must actually compile the current source and preserve
   its real exit/raw guards. Existing31 cases/policies/check are reused only by
   exact equivalence, with no replay solely for style repair. Further diagnostics
   remain actual future evidence, not predicted0.

The two-site rationale and concrete take_cell/fallible-wrapper counterexamples
were sent directly to Readiness before its successor seal. Root retains review
and serial execution authority. This report does not audit the unsealed repair
or authorize source expansion. No source was modified and no compiler, product,
parser/import, prototype or runtime was executed. Only this private review
directory was written. All original final gates remain unchanged.

Source escalation ends with this file. An actual repair/continuation audit is a
separate future task.
