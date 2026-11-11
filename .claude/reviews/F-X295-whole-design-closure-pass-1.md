# F-X295 whole-design source reconciliation review, pass 1

Independent review of Cell's frozen `/private/tmp/s961-f295-whole-design-closure-1` candidate. Verdict: 2 defects, 0 smells, 1 nit. These are finite observer/control closure gaps. No observed-maximum prerequisite or full scalar whole-call LOCAL cap is imposed.

## Custody and scope

Manifest SHA256 `f0b62a42dee4c2fec94bf0d5f037b2ba62a52cbe68d181991f65a04e7cc21c5a`. REPORT SHA256 `2ee733137648b1f5919e71489c60257d747e85b9a7c99077ceb89a38a3c6ecc8`. Both manifest members match hashes and lengths. Of 30 source pins, 29 currently match exactly. The sole changed pin is F302 draft metadata, captured as `6231bf7497c57cfcd4e4e0a0cfbf1842ca335686edf3e60e53b04504a0e94183`, 22216 bytes, currently `afd2faca36c657e9b450d72724f8879dd94f91ad339e23fdf068a2a94912d43b`, 23228 bytes. All pinned product sources, F295 draft and prior allowance packets match. This review does not claim independent approval of intervening F302 draft changes or of the reviewer's own earlier F302 mechanism proposal.

Current F295 draft SHA256 `78897cd0878d88d668e07fdf32ecd1b59669b1c43a3d07ed3ef8ade6fd6f33bd`. Current F296 draft SHA256 `dd039dbec3a550a371522dbe0646235c8e5d7b53906a271ef161b665f0cf1b80` was read for its separate end-to-end contract. No source, canonical document, parser, compiler, product import, collector, test or probe ran or changed. Only this private review was written.

## Defects

### D295-W1, full clone instrumentation omits actual PPT and package clone producers

The whole-design candidate retains the full Word/PPT scope and proposes its new clone rows only for eight Word OXML types plus Native DocumentModel/staging. Its PPT rows remain the old four-unit commit vector, and its OPC rows cover ZIP/read/write and metadata parses. Neither contains a Presentation or OpcPackage clone unit. Sources: `/private/tmp/s961-f295-whole-design-closure-1/REPORT.md:15`, `:24`, `:37`, `:55`, `:94`, `:137`.

These are real separate current producers. `Presentation` derives Clone over its owned package/media/model state, while slide/layout/master records and parsed state have their actual Arc sharing. `OpcPackage` derives Clone over content types, relationships/maps and Arc part values. Actual PPT `try_replace_text` clones Presentation and subsequently stages a package clone. Existing CommitWork has only parsed/serialized/hashed/ZIP rows, so none measures either clone execution. Sources: `crates/rpptx/src/lib.rs:1195`, `:6243`, `:5550`, `:5565`, `:43314`, `crates/oxml-opc/src/package.rs:67`.

Thus an additional semantically equal PPT candidate/package clone could evade every newly proposed clone ledger. This is a missing producer contract under the draft's full instrumentation promise, not a demand for universal copied bytes. F295 already names actual clone sites across Word/PPT, and F299 is a consumer of its work budgets. Sources: `.claude/plans/F-X295-design.md:24`, `docs/hld/14-development-backlog.md:9185`, `:9221`.

Required closure: name actual debug-only Presentation and OpcPackage Clone entry/completion hooks and their reachable owner/API, or an equally complete actual-callee mechanism. Add a finite primitive control in existing owning modules: one real clone on an independently frozen ordinary package/deck has one completed callee clone, nested Presentation-to-package work is classified separately, complete model/member/source equality is checked outside the window, and a second real consumed clone violates the same one-call predicate. Preserve declaration/variant clone order and actual Arc semantics. No universal zero-clone, allocation-byte or public-edit total follows. Revalidate the copied-unit/field inventory when F299 changes package/media ownership, rather than treating root sharing as already implemented.

### D295-W2, new raw-body copied-byte metric has no named positive control

The model clone protocol exposes completed raw BodyContent payload bytes. The finite model fixture contains only two Paragraph variants, followed by a PPr/RPr subcase. Its expected Text bytes are explicit, but no named subcase contains a nonempty RawXml body item or asserts the raw-byte metadata. Sources: `/private/tmp/s961-f295-whole-design-closure-1/REPORT.md:53`, `:113`, `:124`.

RawXml is an actual distinct boxed Vec variant, not an alias of the Text hook. The existing selected-run Source control is a paragraph/field/run fixture, so its retained raw run sibling does not establish this BodyContent raw-byte unit. Sources: `crates/rdocx-oxml/src/document.rs:9871`, `crates/rdocx/src/document.rs:70929`.

An implementation that always returns zero for this new metadata slot would pass the stated clone fixtures and extra-clone count control. Required closure: add a bounded nonempty RawXml variant subcase to the same named clone test, using independently asserted original bytes/length. Assert the exact completed raw-byte metric and unchanged source/model value after one clone, with ordinary Text and property units still distinguished. A second real consumed clone can prove the same raw-byte sensitivity without another public whole-call cap or observed maximum. This is finite positive activation of an already proposed metric, not a new product allowance.

## Smells

0 smells.

## Nit

### N295-W1, OPC proposed literal name omits its existing module prefix

The package work control is written as `tests::f295_package_work_counts_real_read_write_and_preflight_refusal`, while the actual existing module is `package::tests` inside the library's package module. The adjacent parser control already uses the latter form. Sources: `/private/tmp/s961-f295-whole-design-closure-1/REPORT.md:117`, `:118`, `crates/oxml-opc/src/lib.rs:13`, `crates/oxml-opc/src/package.rs:1486`.

Use the prospective fully qualified `package::tests::...` name in the frozen selection/collection roster. No missing binary member or runtime failure is claimed, since the function does not exist yet.

## Source-consistent portions and LOCAL boundary

The proposed LOCAL distinction is consistent with the existing F295 contract. Its canonical four-conjunct frontier requires complete static catalogue custody, a separately approved finite literal roster with applicable semantic/work/refusal/held/reopen predicates and real sensitivity, local routing mutations, scoped review/verification and actual integration. It explicitly leaves outside-roster functionality and all original numerical/full riders final. It does not require an independently fabricated complete scalar locator total. Sources: `.claude/plans/F-X295-design.md:54`, `:58`, `:60`, `/private/tmp/s961-f295-whole-design-closure-1/REPORT.md:141`, `:145`.

Keep the original 16 predicates plus the actual new primitive ledgers as the proposed finite LOCAL contract. Do not promote the `1+2r` owner-scan prefix into a full call budget. The final checked snapshot really calls source reconstruction, namespace closure, fragment parsing and direct-body lookup, and main-part reconstruction can perform a paused debug reference writer. Those remain observed and classified, with no unproved suffix cap. F296 separately requires the actual qualified route optimization, old reader-effect fallback, location/error equivalence and its end-to-end acceptance. Sources: `crates/rdocx/src/document.rs:40281`, `:32775`, `:28853`, `.claude/plans/F-X296-design.md:23`, `:39`, `:75`.

The new Word clone proposal distinguishes actual typed Clone bodies from Arc retention and caller markers. Derived implementations can be replaced in debug only if every original field/variant and its declaration-order cloning is preserved. The current DocumentModel opening proof is an Arc but its value is an owned CT_Document. Staging actually clones package and model separately. Sources: `crates/rdocx/src/document.rs:7945`, `:25205`, `crates/rdocx-oxml/src/document.rs:13725`, `:13109`, `:9871`, `crates/rdocx-oxml/src/text.rs:1671`, `:9642`, `:17196`, `crates/rdocx-oxml/src/paragraph_properties.rs:308`, `crates/rdocx-oxml/src/run_properties.rs:438`.

The writer contract correctly separates outer write_part from direct core emitters, Whole/Frame and paused/unpaused work. Nonadditive nested units, late outer failure after core success and direct Source/core activation remain necessary. It adds no extra writer, stream query or Source pass merely to observe work. Sources: candidate `REPORT.md:66`, `:68`, `crates/rdocx-oxml/src/document.rs:14008`, `:14042`, `:6601`, `:6665`, `crates/rdocx/src/document.rs:8736`.

The parser/ZIP callee distinction is supported. PPT's existing parsed increment precedes a conditional actual parse. Complete facade required-child errors can follow successful core parsing. OPC entry-count preflight precedes ZipArchive and zip_entries validation precedes ZipWriter, so an entry marker cannot stand in for an actual parser or archive/writer. Offered/completed payload bytes and actual Vec length after existing decompression are legitimate separate units. No new IO or changed error expression is needed in the proposal. Sources: `crates/rpptx/src/lib.rs:5733`, `crates/rpptx-oxml/src/slide_parts.rs:427`, `:1006`, `:1337`, `crates/rpptx-oxml/src/notes_parts.rs:100`, `:160`, `:208`, `:247`, `crates/oxml-opc/src/package.rs:117`, `:188`, `:303`.

The proposed Word/document-module, Document-associated and OpcPackage-associated debug interfaces have actual reachable owners. PPT slide_parts/notes_parts are already public modules. The exact new exported symbols and ledgers still require explicit Root adoption and implementation review, including same-thread activation and failure/overflow/unfinished behavior. No current API or activation is inferred. Sources: candidate `REPORT.md:46`, `:55`, `:86`, `:88`, `:94`, `:103`, `:105`, `crates/rdocx-oxml/src/lib.rs:10`, `crates/rpptx-oxml/src/lib.rs:8`, `:14`, `crates/oxml-opc/src/lib.rs:22`.

## Preserved scope and evidence still due

The report preserves 500 original timing keys, the two separate catalogue audits, eight issue families, all 15 original unit/domain rows, the original 16 LOCAL definitions and Issue389's required seven-row family join. Historical Word39FAIL/214PASS includes the audit, not only timing rows. Existing cap formulas remain the reviewed actual units. Sources: candidate `REPORT.md:11`, `:17`, `:29`, `:134`, `.claude/plans/F-X295-design.md:56`, `:143`, `/private/tmp/s961-f295-contract-closure-3/CATALOGUE_SUMMARY.json:1`, `/private/tmp/s961-f295-contract-closure-3/WORK_CAPS.json:1`, `/private/tmp/s961-f295-local-provider-closure-1/LOCAL_ROSTER.json:1`.

The two defects above need source-contract amendments. They are not blocked on unknown diagnostic maxima. The following are later implementation/runtime proof, not additional factual design blockers: actual hooks and field-inventory equivalence, exact executable membership and linked debug visibility, semantic-ready real-work RED/restored GREEN, refusal/error/paused-prefix outcomes, actual finite roster and routing mutations, raw child/source/artifact custody, scoped verification and independent implementation review. An unimplemented HandoutMaster fixture must be frozen before collection and cannot be counted as an executed kind merely from its source anchor. Sources: candidate `REPORT.md:109`, `:118`, `:122`, `:128`, `:130`.

Full ordinary release catalogue functionality, original ratios/sampling, final CI, installed/package/typing/schema/WASM/hash and integrated sprint riders remain pending. The original F285/F286/F289/F294 protocols are unchanged. No provider completion, dependency readiness, production lease or runtime pass is granted by this review.
