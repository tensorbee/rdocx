# F-X405, corrective shared Body provider, all aspects, pass 3

Reviewed the S96.2 working diff against c4b0a4262, 28 product and HLD files, 14713 insertions and 2974 deletions. The user reopened the provider contract needed by F-X362. The original F-X405 delivery and its first two reviews are separate evidence.

**Verdict** 4 defects, 0 smells, 0 nitpicks.

## Defects

### D1, template inventory and formatter writes discard the parent

`crates/rdocx/src/document.rs:62238` passes an absent Body account to the initial and repeated scoped inventory flushes. The numbering emitter forwards that absence to the main document flush at `crates/rdocx/src/document.rs:39233`. A scoped source writer handles its own operation, but ordinary checks inside the same flush can parse and serialize the current main part. They receive the absent operand. The formatter's public-view serializer at `crates/rdocx/src/document.rs:61938` and note-identity serializer at `crates/rdocx/src/document.rs:62359` also discard the account. The public render reaches these paths at `crates/rdocx/src/template.rs:3341` and `crates/rdocx/src/template.rs:3477`.

With a cold parsed or block cache and a retained namespace that requires writing, this work can succeed under an independent allowance. The render's original allowance consequently has too many bytes left for the next producer. Exercise these reached callers with a finite healthy original owner, a one-byte-short owner and a warm cache. Check remaining allowance and the first failing stage, including the formatter's view.

### D2, byte-backed template repeats close and stage under independent accounts

`crates/rdocx/src/template.rs:2330` closes each selected item's namespaces before the byte-backed repeat is imported. The Native helper selects the ordinary OXML closer at `crates/rdocx/src/document.rs:20133`, even though the lower inherited-account closer exists at `crates/rdocx-oxml/src/document.rs:5759`. The repeat retains a live evaluation at `crates/rdocx/src/template.rs:2405`. Its post-import branch calls ordinary staging at `crates/rdocx/src/document.rs:62993`, which acquires credit from the current candidate at `crates/rdocx/src/document.rs:37759`. The candidate already includes imported content.

A repeat with an unscoped selection whose retained child needs an inherited declaration can therefore create new namespace bytes without charging the original render and then acquire another allowance from the expanded candidate. Exercise the real Bytes and Source branches with the same selected content. Confirm consecutive copies share spent work, and a failing copy leaves the input document and package intact.

### D3, a failed operation can permanently poison a shared parse cache

`crates/rdocx/src/document.rs:10053` initializes the retained source's `OnceLock` from a read using the current operation's account and stores any error as `None`. Even otherwise-valid XML fails the final zero-byte admission on a refused account at `crates/rdocx-oxml/src/document.rs:22547`. The child cache similarly installs a permanent empty result at `crates/rdocx/src/document.rs:16370`, and the unchanged-main proof does this at `crates/rdocx/src/document.rs:34184`. The staged clone shares the parsed state with the caller at `crates/rdocx/src/document.rs:33136`.

Starting from a cold shared record, a refused candidate can therefore make a later healthy retry or sibling clone permanently forego an otherwise valid proof. That changes the actual parser and writer work of the retry. Exercise a refused attempt, a healthy retry on the same source and an independent healthy control. Cache only outcomes valid across operations and preserve sticky refusal on the first attempt.

### D4, superseded repair scripts remain after their edits were applied

`/private/tmp/s962-provider-analysis-dx05j40n/setter.py:54` is a one-shot script which writes the earlier reconciled files over the working tree. Its edits are already present in the reviewed source and later changes have superseded it. Remove obsolete editing scripts during remediation. The approved read-only export, running qualification logs, and original executable still used for baseline comparisons have distinct active purposes. The generated samples directory also needs cleanup after the pending harness run.

## Evidence and remaining gates

The frozen lower suite passed all 1591 tests. The preceding scoped Native runs passed 33 template tests and three writer and setter tests. The latter exercise partial insertion order, inherited w14 assembly and failed-setter custody at `crates/rdocx/src/document.rs:90742`, `crates/rdocx/src/document.rs:90873` and `crates/rdocx/src/document.rs:90983`. These tests do not exercise D1 through D3. The current Native full suite, hash harness and final integrated gates had no completed result in this pass.

The held-model constructor, actual account move, scoped source reader, optional capture in the lower reader, conditional declaration writer and final public commit were inspected. The last commit boundary checks the original account at `crates/rdocx/src/template.rs:3876`. This review qualifies only the corrective provider needed for F-X362. The historical F-X405 matrices and broader callers require their own evidence.

## Other aspects

The correctness, contract and tests aspects yielded D1 through D3. Hygiene yielded D4. No additional panic, OOXML child-order or structural finding was identified in the reviewed paths. No new test file or file-writing regression helper appeared in the diff.

Smells and nitpicks both have zero findings.
