# F-X387, Source96 applied microscope, pass 31

**Reviewed**: Frozen Source96 applied comparison change, 153 added lines and no removed lines. Scope is two existing buffered walkers and the existing Native inventory-work test body. This is an independent static review of the actual worker and sealed packet, with no source changes, compiler, runtime or target access.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. The Source95 applied30 buffer-copy finding is closed in this source composition. Actual-source qualification remains pending with INT.

## Authentication and boundary

Read AGENTS, CLAUDE, the canonical workflow and microscope command, Source96 HANDOVER and the sole F387 design contract including INT's Q2103 remediation adoption. The actual 21-member Source96 manifest fully authenticates, SHA-256 `7869382ee51cc8a7e9917a4bfd089cd795c252c01b1ac52ade42868163af34c2`. Its BEFORE tracked inventory equals Source95's AFTER inventory exactly.

All 7,109 actual worker tracked-file byte, hash and mode identities match Source96 AFTER. The sole changed tracked path is `crates/rdocx/src/comparison.rs`. The 355-source inventories preserve the other 354 paths. The full index bytes, all tracked modes and all 30 actual configuration pins are unchanged. All three actual quick-xml dependency files authenticate against DEPENDENCY.json.

Actual comparison is 4,227,932 bytes, SHA-256 `8206200ab0292221a051d8aa3ad7e9e970a063a36b80c762d38f7f1a890c7901`. Removing exactly the two changed walker bodies and the existing changed work-test body from BEFORE and FINAL leaves byte-exact remaining comparison source. This independently verifies the operative patch boundary rather than relying on SCOPE.json alone. All Source95 lower, other Native and five HLD changes remain exact. Lower text remains Source93 `064e03fcbd2d32dee65de7c8f98015abad21d40a10f6cd68c7a0d09e7ad72ae7`. The selected external client's four manifest members still authenticate unchanged.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Review disposition

### Actual buffered copies and failures

At `../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:5082` and `../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:49072`, each walker saves the actual caller-owned buffer length immediately before its single existing read. The new charges use the checked returned length increase. Each success, EOF and error path charges once before the buffer is cleared or the saved error is returned. There is no inferred consumed-input credit, replay, wrapper-size estimate or hidden allocator claim.

The prior event and error ordering remains intact. Successful event counts remain after successful reads only. A failed read retains actual copied bytes and capacity without becoming a successful event. The scoped walker's existing metadata capture remains a separate operand. Its capture.event, finish and abort ordering is unchanged. The inventory still passes capture None, so work observation does not enable materialization or source eligibility.

The pinned quick-xml 0.41.0 source supports the observed-buffer measure. `quick-xml-0.41.0/src/reader/buffered_reader.rs:80` appends literal text to the provided Vec. Its read_with at line 191 pushes the markup opening byte and appends available markup bytes, retaining partial bytes on an EOF syntax error. `quick-xml-0.41.0/src/reader/mod.rs:405` propagates that read error without clearing this caller buffer. `quick-xml-0.41.0/src/reader/ns_reader.rs:251` uses the same buffered event path before namespace resolution. This verifies concrete exposed copies rather than assuming that input consumption always equals copying.

### Discriminating source-derived tests

The existing `f387_conversion_inventory_work_keeps_real_traversal_and_failed_prefixes` now contains literal controls for both walkers. The direct ASCII fixture has no BOM, entity, trimming or event expansion. Its exact copied-byte expectation follows the actual buffered markup/text implementation. Removing the second five-byte text preserves stack, span and buffer capacities while removing five actual copy bytes. A reused accumulator adds the same measured operation again. Reverting only the production charge fails these assertions.

The scoped fixture uses an empty inherited scope and real default Word binding in the literal child. Its expected copy total separates the scope Writer bytes, owned wrapper bytes and independently copied parsing-buffer bytes. Removing the second text removes both its wrapper copy and its parsing-buffer copy, so the test discriminates the former wrapper-only accounting. Metadata capture remains None. Returned span equality is checked against the ordinary path.

The direct incomplete tag retains the actual partial caller buffer after four completed events. The scoped unterminated quote also copies its appended closing-scope text before failing. Both controls compare actual None and Some error strings, require the source-derived completed-event counts and include the failed read's exposed bytes. Their expectations follow the inspected read_with and error-propagation code rather than an observed runtime total. The deliberately full copy counter preserves ordinary spans, marks invalid and does not replace output with a new semantic error.

### Preserved Source95 composition

The exact outside-body source comparison preserves every original conversion selector, independent literal Complex reference, populated readonly mapping test, strict semantic equality and qualifier, source custody check and original/current failure-order control. Source95's Q2096 None-position insertion and unchanged fact-index values remain exact. The lower optional work signature, lower namespace work implementation, mechanical caller migrations, HLD compatibility obligations and selected genuine external None/Some scenario are also unchanged and retain the static dispositions recorded in applied30. No new helper, selector, public type, field, signature, Source role, allowance or product file appears.

## Qualification limit and handback

These new controls remain uncompiled and unrun in this review. Rustfmt and authenticated source are not qualification. INT must refresh the source closure and run the affected current lower/Native checks, complete conversion selectors and applicable riders. The changed shared lower source still needs current lower qualification. External-client compilation must use the actual qualified lower artifact and its source/config/tool/dependency closure. Existing integrated/final application, hash, strict three-host SemVer and F-X321 duties remain pending. This clean static pass supplies no execution result or gate waiver.
