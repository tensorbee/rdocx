# F-X304 Word borrower contract review, pass 1

Independent reviewer: s96_parallel_readiness. Proposal author: cell_picture_review. This reviewer did not author the candidate.

Verdict: **0 defects, 0 smells, 0 nits in the bounded Word source/propagation proposal.** This does not approve the whole F304 draft, prove compiler/generated-macro acceptance, establish a panic, demonstrate real concurrency or authorize execution. No product, XML parser, import, compiler, thread, test, native application or timing ran.

## Authenticated scope and independent inventory

Read complete REPORT/HANDOFF, CALLABLE_ROSTER, LEXICAL_BORROW_SITES, RETURN_PROPAGATION, preparation failures and source custody in `/private/tmp/s961-f304-word-borrow-closure-1`, current F304 draft, actual named Word roots/callers and locked PyO3 primary source.

- MANIFEST SHA256: `6c329bd9669733b72aa4b5f37b89d8bc4c0c8253347dfe53b05dd16cc262ecc2`.
- REPORT SHA256: `b71bf0a327c88d74d505dcc6bf2f9357e85c2034677e6d5bbcfd75cd2ccc33f0`.
- CALLABLE_ROSTER SHA256: `5118dd05f130605c0e12c69083db9fc46a218a4249cd63bad7c738a211528351`.
- LEXICAL_BORROW_SITES SHA256: `ff7a4f1155808545f64af1a2a69dd4c43f32439280827416e285c5859f992aa5`.
- RETURN_PROPAGATION SHA256: `9c1977d7225f8cefbaa1729ddbeae29a69e88733d2c30993fe8f0de53986c963`.
- Current F304 draft SHA256: `9c6b7ed8ee3ac5ffff86c86819479626ab6167263f36a192c00609187e2b8547`.

All seven manifest members and 25 source/evidence pins authenticate by exact SHA256 and length. Independently enumerated actual borrow/borrow_mut calls over all current Word binding Rust source files using a separate source-only lexical masker for comments, strings/raw strings and character literals. Its291 site multiset matches the candidate exactly, including same-line distinct receivers. That metadata utility ran no observed code. Classified root/nonroot types were checked against actual owning fields, receiver types and casts, rather than derived from the lexical count alone.

## 1. Root inventory and receiver domains

**0 defects.** The291 lexical sites partition as207 production PyDocument root acquisitions,51 test-only sites and33 production nonroot Python values. The207 roots appear in176 functions. Per-file counts are document94, formatting8, paragraph25, run16, table64, lib0. Shared/mutable counts are127/80. The packet accurately describes source occurrences and containing functions, not executions, reachable concurrency combinations or allocation counts.

The33 excluded production sites have concrete other targets: mail-merge/source/settings/rule values, form definitions/positions, paragraph/run/table/cell arguments, range/story/item values and fresh Font facades. For example root access through a paragraph document is distinct from borrowing that paragraph itself at `crates/rdocx-py/src/document.rs:12312-12319`. The two PyCell borrows in Table.merge at `table.rs:2314-2315` are not root borrows, while this.document's later acquisition is. Run.font delegation at `run.rs:486-506` borrows the Font facade, whose real root helpers are separately included. No newly invented pointer/alias mechanism or blanket conversion of these other values is proposed.

Existing generated PyDocument receiver guards and child-object guards protect different Python objects. Actual held paragraph text reads the document root at `paragraph.rs:942`, before its optional cached text, and again at :957 after validation. The proposal correctly requires the root conflict to propagate before those successful cache/default paths. It does not treat a PyParagraph guard as a PyDocument guard.

## 2. Py versus Bound signatures and error channel

**0 defects.** Of the207 roots,201 are actual `Py<T>::borrow(py)`/borrow_mut(py) and six are Bound no-token methods. The six actual root sites are `document.rs:12319`, :12337 and :12349 in create_note, :14998 in comments, :15392 in section and :16223 in story_items. Their receivers are Bound<PyDocument>, including explicit Bound self rather than a generated borrowed native receiver. The proposed replacements preserve the two different signatures.

Locked PyO3 instance.rs:1618/:1655 are panicking Py borrow methods, while :1672/:1684 provide fallible methods with a Python token. Bound fallible methods are :601/:611 without that argument. Their returned guard retains the actual acquisition kind and lifetime. pycell.rs:729-736 converts PyBorrowError to RuntimeError with Already mutably borrowed, while :760-767 converts PyBorrowMutError to RuntimeError with Already borrowed. Direct question-mark propagation into PyResult uses that actual channel. It does not route the error through rdocx_to_pyerr, stale handling, a cache miss or a default value.

The actual generated &self/&mut self extraction at PyO3 impl_/extract_argument.rs:207-219 uses fallible PyClassGuard, with the actual checker acquisition at pyclass/guard.rs:104-115. Existing already-borrowed helper parameters need no extra acquisition. REPORT:35-39 correctly leaves real compiler/Ungil/macro validation pending and makes no observed or universal panic-free claim. No Mutex, unsafe Send assertion, new trait/module, feature or public Python parameter follows from the proposal.

## 3. Forty-three return propagations

**0 defects.** RETURN_PROPAGATION declares43 concrete existing Rust return changes:40 exposed Python getters/methods and three private helpers. Each wraps its original successful type in PyResult without changing successful installed Python values. The helpers are AppProperties.text and CoreProperties.read/text. The other changed callers and existing PyResult propagation sites are identified.

The actual Settings roots at `document.rs:2726` and :2742 retain Option<bool> and bool success. CustomProperties length/get/contains at :3748/:3804/:3801 retain usize, optional value and bool. In particular getitem at :3767 must propagate get? before mapping successful absence to KeyError, and contains retains the empty-name false short circuit before any get/root access. Existing set's validation/extraction at :3814-3842 remains before the mutable acquisition.

AppProperties.text at :3893 currently uses successful optional application-property absence and the same cloned concrete model plus Rust field callback. Its six text getters and15 scalar getters need the specified fallible success wrappers. Missing properties remain successful None, with no callback on absence. This Option-to-PyResult boundary is explicitly named rather than treating the old Option question mark as a ready compiled edit.

CoreProperties.read/text at :4231/:4255 must propagate root failure before empty-string default. Existing date at :4271 matches the successful read before date parsing, and revision at :4383 applies its trim/parse/nonnegative-zero mapping only to successful optional data. The twelve affected non-Result getters are all in the propagation roster. Authored revision validation at :4390 stays before write. The proposal does not reclassify native errors, invalid dates or conversion errors as borrow conflicts.

ParagraphCollection and TableCollection lengths at `paragraph.rs:1201` and `table.rs:388` retain actual counts. Their getitem callers at paragraph:1209/table:393 and TableIterator at table:440 must propagate fallible length before their existing key/end/index work. Later item construction and its existing failure/index ordering are not licensed to move. A refused length observation cannot be treated as zero or successful iteration end.

## 4. Conditional acquisitions and temporary scopes

**0 defects.** The proposal identifies the concrete sites where adding a question mark mechanically is insufficient.

ParagraphCollection length and ParagraphIterator next at `paragraph.rs:1201-1205` and :1254-1259 use a conditional cache-miss closure with a second shared root borrow. The first guard's original temporary lifetime spans the expression. REPORT:59 requires keeping that guard through the conditional second acquisition, preserving the first cached query, no unconditional fallback and no consolidation into a new read schedule. Iteration advances only after the successful count observation, as the old :1260-1264 order requires.

Cell.tables at `table.rs:2449` and CellParagraphCollection.item at :2874 acquire the root within an owner Option::and_then. REPORT:60 requires an explicit local match preserving None's no-acquisition branch and Some's actual cached query, with conflict propagation before the later physical fallback. It prohibits Result.ok(), eager acquisition and treating borrow refusal as absent cache. Existing earlier validation and the item's separate root capture at :2870 remain distinct phases. The original temporary guard drop point must be retained.

Paragraph.set_style at `paragraph.rs:1133-1143` already has a Result-returning style lookup closure followed by transpose. Its successful None branch keeps no style lookup there. The root try_borrow can propagate through that same concrete Result. No broader root, style or Source permission is needed. Identity-only belongs_to checks remain identity checks, not new root acquisitions.

These are proposed expression rewrites requiring actual compiler and affected runtime proof. The report does not claim the inventory itself has performed them or proved every future receiver alias.

## 5. Word save and attached phases

**0 defects.** Actual save at `document.rs:13350` receives &mut self, so the existing generated mutable root guard covers the call. Path extraction happens first, followed by path PDF rejection, then the already detached path-save at :13362. The stream branch obtains write attached at :13365, calls actual mutable Native to_bytes at :13368-13371, constructs PyBytes/calls write attached at :13372 and retains the actual extracted-usize short/invalid-count error at :13373-13376.

The proposed new detach encloses ONLY that native serialization under the same live mutable guard. It captures the native &mut Document and Rust-owned arguments, while keeping Python/Bound/PyDocument receiver and callback objects outside. The exact guard must remain live through error mapping, allocation, callback and count handling. There is no drop/reborrow gap, staging clone, scope publication or cache reset inserted to obtain a different borrow outcome. Native serialization's existing mutation/normalization behavior remains the baseline, including where later callback/allocation failures occur. The task does not invent a stronger rollback policy.

Existing mutable serialize/to_bytes at :13382 already detaches with its root guard. sign/verify at :13315/:13333 and shared text/HTML/Markdown/export intervals are separately attributed existing controls. They do not prove a newly observed failure or license shared reads to refuse other shared reads. test_core.py:589's named .pdf stream remains a stream because actual PathBuf extraction failed, not a path PDF branch.

Constructor/open keeps seek/read/strict bytes handling at :486-514 attached and in order, with path chosen first at :517-522. Only successful Rust-owned native open/from_bytes work may detach. No same-root held-child conflict is fabricated before a constructor publishes a root. Real closure capture bounds, including PyO3 marker.rs:561's Ungil requirements, are uncompiled prerequisites.

## 6. Custody, controls and approval limits

**0 defects.** The source pins bind current actual files rather than a guessed current HEAD. Preparation failures retain the interrupted source utility, denied process-list command and preseal prose assertion without product credit. No old failed or missing observation is silently called current success.

REPORT:76-80 accurately requires implementation of a real Word overlap carrier. The PPT helper is only a source pattern. Real native-interval overlap, exact PyO3 errors, cached/uncached held root reads, mutable child routes, scalar/default/property/iterator/Some-None propagation, same-source semantic/output/reopen checks, shared-read versus mutable-conflict behavior and attached callbacks remain actual evidence gates. Thread start, sleep or independent Python progress is insufficient. No207-site Cartesian campaign or elapsed ceiling is added.

The proposal's finite source roster and propagation contract are reviewable. Whole F304 approval, actual Rust/macro/Ungil correctness, installed success/error/typing contracts, actual child/receiver guards, concurrent overlap, held/fresh/revision/atomicity and Word/PPT union remain pending. Original HLD03/10/12,49 hash keys/7 pixels, Source/resource/FFI/WASM/package/final consolidated obligations and the14-draft barrier remain. No Q06-12 answer, F286 equivalence waiver, user budget or implementation lease follows.

Only this private review file was written. Candidate, source, canonical plan and all retained evidence remain unchanged. Review ends here.
