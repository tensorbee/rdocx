# F-X363, implementation microscope, pass 1

**Reviewer**: Codex /root/contract_337, nonauthor of the plan, prototypes, production and tests. My earlier F363work consists of the independent design reviews, not implementation authorship.
**Reviewed**: frozen work/f-x363-codex, actual Baseb343fda28842bf2002e117a75afb5b653a1b2905 through Source887f9bb023058d42ffdd887a339de46fd28f270f, including tests-only9706d79c. Complete three-file diff read:641insertions,2deletions. This is the committed range, not an empty working diff.
**Verdict**: 0 defects, 1 smell, 0 nitpicks.

Only this worker review report is written. No Source, test, HLD, plan, status, Cargo, target, probe, evidence, temporary file, preparation or commit is changed. All repository citations refer to the frozen worker. No held worktree or retired target is read. End the review after this report, returning ownership to INT without remediation.

## Defects

None. 0 defects. No production fault in the actual three-line repair was demonstrated by this audit.

## Smells

### S1, exact registered A1 fixture is absent from the formal regression evidence

`.claude/plans/F-X363-design.md:80` explicitly requires the exact registered marked fixture and its plain partner. Its identity is recorded at:32. The actual retained `/private/tmp/s961-f353-design-1/f362/bom-unchanged-reader/fixture.xml:1` authenticates as43cf94ce16eb22debdbaa7998d7b57b2eb0cc4b8c91a1b0d4e01a542caa80cbf,242bytes. It contains the leading signature, A&amp;B paragraph and one C table, whose physical table/row/cell starts are134/141/147. Removing only the signature gives the239byte plain partner, SHA256e2b45d77617650ac2c45bda1a86090b5a33f16bd392323028d13226074963a58.

The formal direct assertion at `crates/rdocx/src/document.rs:59023` constructs a different ten-case matrix. Its table at:59067 includes tblPr/tblGrid, empty/foreign children and nested rows. Its introductory text at:59074 is plain or multibyte/FEFF, not the registered A&amp;B input. The independent assertion at:59117 correctly discriminates that matrix, including actual132/311marked keys. It never invokes the helper on the exact registered bytes or plain partner. Neither other owned tests nor authenticated receipts establish that exact input. INT likewise supplied no qualifying formal receipt after checking the original fixture and current evidence.

This is an existing F363A1 contract/evidence gap, not an inferred failure of the current algorithm or a new outside product invariant. Preserve every actual current10/8/48+24success and four genuine negatives. Add the exact registered marked bytes and plain partner to the existing direct test, assert independently located whole-part table/row/child boundaries and applicable original namespace/scoped context, and obtain genuine original-helper semantic RED plus fixed GREEN. Retain the old evidence and use a separate normal test-remediation phase. A larger matrix on different input does not waive the expressly retained unreduced fixture. No production change is recommended unless that discriminator actually exposes one.

This implementation S1 is separate from the earlier design S1/Q93callback discriminator, which remains properly addressed. INT owns central intake/disposition against existing A1 and the next independent pass. The present pass cannot supply the zero-finding microscope required for LOCAL completion.

## Nitpicks

None. 0 nitpicks.

## Frozen identities and scope

Read IMPLEMENTATION-HANDOVER.md first, authenticating d89fe3005851cc8580860577494740948ccf05589f85604500ee543da27f82da. Reviewed approved contract25312f3c, prior independent design9ae6a768, progress, complete source/diff, current callables and HLD work list. Applicable CLAUDE/WORKFLOW/design/microscope/generated instructions match the previously read versions. The approved contract retains the prior fully read264line body except approved status and its separately read approval tail.

Independently authenticated all170files in MANIFESTa7cb9bc36c668c1db69479c9dd00af1e61db80a3a3efee13da9a7d19286e650d. The manifest has a files dictionary, no count field. REVIEW-SOURCEf7eeb9a15bf0f37623dc9934dadb1b16eb921fa046161c03d1ddcd6339e04334 and FORMAL-REVIEW.diff007704707a5affd47b684ffbce7798a15659395603db8b0c8876d53b862b506a match. All5013tracked hashes and all358current compile inputs authenticate, with worker clean at887f9bb0 before this report.

Final Native is e7c9ede17269704d9702a25f519db669863b9dd1badbb2e6cae44d3b77509faa and FINAL-SOURCE358.json is22a21641bb2d01a777206c493472f62f511ae7d8189ddfcba8ed9dde90fbd419. The earlier FIXED-GOLD9caf/3f75snapshot and d47d8e71artifact are historical first-fixed evidence, not final shipping identity. Current F342text77b779b1/pPr66decbf9, F360Field eeb39aad, F365Templatefe5af81c and all other357compile inputs remain exact to claimed Base.

Independently removed the owned624line test region in memory and substituted the exact original helper. The remaining complete Native file equals actual Base byte-for-byte, including all F365/F364/F320production and original tests. The fixed helper hashes to ea5a64e96b0ef88835fdf3765dbcac9e26610d33ed2f603d6d9243dfdf10bdae. HLD04adds8approved intent lines and HLD10adds6, with no additional scope/API/admission change.

## Algorithm, bounds, grammar and current Source

At `crates/rdocx/src/document.rs:19316`, the existing exact-input displacement is bound once. Before/after reader positions receive it at:19323/:19327, before use as table keys, direct child ranges, parent frame starts and whole-input namespace/tag bases. Ordinary/interior FEFF receives zero, leading EFBBBF receives3. No source stripping, normalization or character-count translation occurs.

The fragment-relative story_element_end is unchanged and still adds its supplied physical base once. Namespace admission, opaque frames, property/grid exclusion, row flags, original direct-child order and ordinary errors are unchanged. The offset stays in the supplied slice domain. The addition does not invent a new independent untrusted magnitude beyond that slice. No additional panic or bounds defect was found.

Read the scoped comparison, both public matrices and refusal test completely. Current A4uses the existing actual owned selected Source, checks original physical bytes/ranges/scopes/full locations against unscoped inventory, performs a real paid repeat and verifies foreign-operation refusal. It does not assert future F362parent-Arc borrowing or claim its cost. Future exact F362parent/range composition remains A6, without a reverse dependency or waiver.

Public callbacks compare complete qualified original ContentLocation captured before rendering, with nonzero related owner and distinguishable expanded output. Counts, scalar-free loops, order/path/occurrence, table topology, namespace and reopen observations remain. Marker/callback failures retain zero/one callback semantics and document/package/held-model atomicity. Actual PAGEpreparation precedes17paid copies and foreign/sticky refusal. No raw equality, Source role promotion, quota renewal, new API, Core/lower/Field change, module, crate, generic, trait or bridge is introduced.

## Independent immutable executable replays

Checked the five test bodies before replay. Removed all optional RDOCX_/FXenvironment flags and retained stack8388608. Ran archived executables with nocapture and one test thread, capturing output in memory. No files, Cargo, target or evidence writes. Every artifact hash matched before/after. Recorded opt1semantic profiles are not RSS/timing or Native application qualification.

| Actual artifact/filter | Child and observations |
|---|---|
| Base10706fbc, fx363 |101,0PASS5FAIL. Direct plain control precedes physical mismatch. Body24plainPASS24markedREFUSE and related12plainPASS12markedREFUSE, with4scoped plain successes |
| Final018b1cb9, fx363 |0,5PASS. Direct10/scoped8/body48+related24, complete original callbacks and plain/marked atomic/source controls |
| omit-before777e1db0, qualified direct exact filter |101,0PASS1FAIL, marked keys129/308versus132/311 |
| omit-after8f426197, same exact filter |101,0PASS1FAIL, correct keys but empty ends168/197versus171/200 |
| doubled354ec2c, same exact filter |101,0PASS1FAIL, marked keys135/314versus132/311 |
| all-inputs341746fc6, same exact filter |101,0PASS1FAIL, first plain input wrongly receives3 |

Full final artifact SHA256 is018b1cb9534092cf3997f4bfbb20e363bafb49692c18ca7595fba3d70e22aea4. Actual in-memory output hashes are c00669fe90b90e7d19e410f08a48018871eadc21c702bc4340ba48634df5d894 for Base and9e42290125a255ac868e41b6cf225e0c5b78f7954f26cb2e9ca4ffe5d83fe362 for final. Final replay observes both plain/marked marker0callbacks, callback1atomic and17real paid copies with foreign/sticky rejection. Base does not reach the later marked callback/Source controls, and they receive no Base credit.

Each variant's actual compiler0, altered Native/358identity, physical assertion and exact358restoration authenticate. Only one compile input changes. All four original short-exact0test observations remain uncredited. My replays use document::tests::fx363_template_table_children_have_physical_source_coordinates with --exact, selecting one actual test each. Some matrices stop after a decisive assertion, with no invented remaining-row completion. These are fresh formal variants, not borrowed prototype coordinate or F365callback mutants.

## Gates, preserved attempts and not found

The initial directory failures, two prewrite guards, first module-context fmt1, four zero-test selections and environment-metadata correction remain explicit. Full-module Rustfmt changed wrapping, commas and a redundant owned-test expression block, not merely bytewise whitespace. Literal/assertion inventories and all original Native code/tests remain retained. Final rebuilt5PASS applies to actual e7c9/22a shipping bytes, not relabelled first-fixed gold.

Authenticated all six current scoped receipts/logs: fmt, affected all-target check, strict all-target/all-feature Clippy, prose,26adapters and diff each exit0 with exact final358and both HLD hashes. Recorded additional36inherited controls on the same final artifact cover F3203/F3645/F36521plus7template/source cases. I consumed those guarded outcomes without claiming another execution or a whole suite. Baseline49 remains a15fbb00unchanged, with no re-record or new harness run.

Apart from S1, no additional defect, smell, nitpick or outside finding was found in coordinate correctness, physical/relative context, grammar/opaque/order preservation, bounds/errors, current callback identity, Source/resource authority, atomicity, test discrimination, structural/API compatibility or HLD conformance. Preserve all actual five-test GREEN and72public successes at their precise asserted boundary.

Actual LOCAL still requires resolving S1, independent zero-finding review, reviewed integration, passed status policies and actual source ancestry before F362claim. Future F362A6composition and all final Source/resource/schema/bindings/Python/CLI/WASM/Native/Word/hash49/hostedCI/three-hostSemVer/RSS/timing/risk/fullverify/sprintreview/delivery remain pending. This report performs no approval, prepare, completion, ledger or status action. End the audit here and return worker ownership to INT without remediation or target/executable hold.
