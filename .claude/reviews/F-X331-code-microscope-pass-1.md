# F-X331, code microscope, pass 1

**Reviewer**: Codex agent `/root/contract_337`, independent of the implementing agent `334`.

**Reviewed**: `--working` on `work/f-x331-codex`, immutable HEAD/Base `aee9805920781706ad4b2cf860160edac21dfdab`. Seven tracked files, 1791 insertions and 74 deletions. Complete diff SHA256 `9cae92b4be1fa57de75b7bf222ce4e9413625a7ff0a04d084ddca090880b607b`.

**Verdict**: 3 defects, 0 smells, 0 nitpicks. The local microscope gate is not satisfied. No preparation, provider completion or final acceptance is approved by this report.

## Defects

### D1, the new word scanner disagrees with accepted field quoting and whitespace

`crates/rdocx/src/field.rs:15146`, `crates/rdocx/src/field.rs:15150`

The scanner closes a quoted token at the first raw quotation mark, including an escaped quotation mark. It also recognizes only ASCII whitespace. The existing accepted-field lexer recognizes escaped quotes and backslashes inside quoted words and uses `char::is_whitespace` (`crates/rdocx-oxml/src/text.rs:31482`, `crates/rdocx-oxml/src/text.rs:31505`). Thus the new scanner can reinterpret literal tooltip text as a switch or miss a real switch entirely.

An actual public template with two copies of bookmark `Loop` and instruction `HYPERLINK \o "say \" \l Loop \" end" \l "Loop"` publishes copy 2 as `HYPERLINK \o "say \" \l MailMerge1 \" end" \l "Loop"`. The literal tooltip is corrupted and the real anchor still names copy 1. `TOC \o "say \" \b Loop \" end" \b "Loop"` likewise changes the literal quoted text and leaves the real range on copy 1. The exact expected result keeps the quoted argument byte for byte and renames only the final real slot.

`HYPERLINK` followed by U+2003, `\l`, U+2003 and `"Loop"` is accepted by the existing parser, but copy 2's anchor remains `Loop` instead of `MailMerge1`. All three inputs reproduce through versioned, legacy and formatter rendering, and rich mail merge: 12 wrong observations. This violates A12/A18 and the adopted whole-word, slot-only reference contract. Align token boundaries with the accepted field grammar and add discriminating exact output assertions for both lexical variants.

### D2, an external target after an option is mistaken for a local link

`crates/rdocx/src/field.rs:15179`

The target check inspects only the second lexical word. A target is the first positional argument, which can follow an option and its argument. `Field::new` actually parses `HYPERLINK \o "tooltip" "appendix.docx" \l "Loop"` with positional arguments `["appendix.docx"]`, plus separate `o` and `l` switches. Nevertheless, the new check sees `\o` as word 2 and admits a local remap.

With two bookmarked copies, every tested route rewrites the second field's external anchor to `\l "MailMerge1"`. The correct result keeps `\l "Loop"`, since it belongs to `appendix.docx`. There are four actual wrong observations, one per versioned, legacy, formatter and rich route. This violates A17/A18 and the explicit external-target exclusion. Determine whether the accepted instruction has a target argument rather than assuming its lexical position, while preserving the existing target-first controls.

### D3, the first-argument replacement can overwrite the field keyword

`crates/rdocx/src/field.rs:15829`, `crates/rdocx/src/field.rs:15832`

For an instruction with leading whitespace, `command_end` points to that leading whitespace. Searching from there for the bookmark name can match inside the field keyword rather than its argument. The newly followed NOTEREF path exposes this directly: bookmark `REF` and instruction ` NOTEREF REF \h ` produce ` NOTEMailMerge1 REF \h ` in copy 2. The correct output is ` NOTEREF MailMerge1 \h `.

The retained REF route also produces ` MailMerge1 REF \h ` from ` REF REF \h `, instead of ` REF MailMerge1 \h `. Inspection of the predecessor patcher shows that REF's substring-search flaw predates this change. The new NOTEREF consumer and the current shared contract still require a correct argument span. Both public inputs reproduce in all four routes, eight wrong observations. Select the actual first argument's byte range without searching through the command or unrelated operands. Add assertions retaining the keyword, spacing and flags while changing only the bookmark slot. This is separate from the accepted duplicate-name and first-copy-empty policies.

## Smells

Zero smells found. The lexical defects above are reported as actual defects rather than counted again as maintenance smells.

## Nitpicks

Zero nitpicks found.

## Authenticated scope and retained evidence

`FROZEN-SOURCE.json` authenticates at SHA256 `f95657472df8609317a1b7bb0b5dcec269d66177fa0dacf51e1c18b3cf9571aa`. All seven tracked file hashes, the live diff and all 358 frozen source/config inputs were checked directly. Product identities are field `d661d72e`, template `f8c1710f` and document `075a539d`, with integration `ba015a24` and plan `ad77eb5f`. The canonical workflow, microscope command, approved plan, HLD references and progress record were read. Source review traced template first-copy selection, global unique-name counting with the stored main part excluded, kept-name consumption/reset, the copied-header predicate and both reference collection and patching. Non-template callers retain empty template-only name sets. No additional allocator or publication defect was found.

The new public regression's function-local helpers and exact observation vector were inspected against the retained probe and expected transport. It covers 126 observations, including owner references, field evaluation, formatter calls, retained refusals and package identities. Actual claim-Base RED compiled and failed its assertion with all 126 outputs matching the reviewed Base and 46 differences from fixed expectations. Fixed GREEN is actual. The F329 old-expectation run emitted 70 rows, exactly 44 changed. Its re-pin script changes those 44 expected values only, with all fixtures, labels and the other 26 preserved. Final integration passes both tests, and the bounded library filter passes 95 including the reference-switch unit test.

Nine retained command logs were rehashed against receipts, and the final integration and library artifact hashes were checked. Formatting, strict all-target/all-feature rdocx Clippy, prose and 26 adapter checks are recorded as passing. The initial generic Python PATH omission remains disclosed. The later pinned Python 3.12 runs execute the same identified artifacts without rebuilding and separately pass two integration tests and 95 library controls. These facts do not turn the earlier environment into a pinned one or constitute a full Python suite.

`PASS5-AUTHENTICATED.json`, `MUTATION-APPLICABILITY.json` and the independent pass 5 report preserve exact product identities and distinguish render reporters' child exit 0 from semantic kill sets. M1/M2/M3/M5/M6 have authenticated historical render differences of 88/3/43/17/2. M4/M6/M7/M8 have actual historical unit assertion failures. The earlier M4/M7/M8 render sets remain historical observations of 7/4/2, not new worker executions. The new assertion port and actual Base/fixed outputs support their applicability. Their existing fixtures do not discriminate the three defects above.

## Independent public challenges

The reviewer's own scratch is `/private/tmp/s961-f331-micro-code-pass1`. It compiles only a new probe with rustc against the authenticated read-only producer libraries. No Cargo invocation, worker mutation or target sharing occurs. `PREFLIGHT.json` binds the exact source, cwd, compiler command, producer libraries and frozen source manifest. Rust 1.97.1, the pinned oracle and Python directories and stack 8388608 are selected. Optimization level 1 is semantic evidence only.

`WITNESSES.json` retains 28 exact public observations: seven cases across versioned, legacy, formatter and rich mail merge. Four ordinary local-link controls match. The 24 wrong observations are grouped under D1, D2 and D3 above. The probe's child exit 0 is reporter completion, not acceptance. Original narrower campaigns are preserved under first/second prefixes. No initial compile failure or unobserved run is credited.

Final probe source SHA256 is `b9bc5e6abf5d77cca354348f1e7bf0038a8e884f40c048998e085928efc7f371`. Executable SHA256 is `85e1a80837f4a18ca5dc709f14b3236a15699a73af4344ca2f45c9c5e71e4e58`, log SHA256 is `95acfed1bf95be0ca5e7043a00080ac06634cf1951c18d05b67ab13616188770`, actual compiler exit 0 and actual child exit 0. All seven worker inputs remain unchanged after the run. The rich route uses the same authored document as the template routes, without template expansion, and directly tests the shared identity/reference remap on its second record.

## Other aspects and acceptance boundaries

Panics, OOXML placement/preservation, structural rules and the reviewed allocator lifecycle yielded zero additional findings. The actual failures are successful publication of wrong instructions, not malformed source or unrelated panics. No public API, module, dependency, baseline update or product file outside the approved list is introduced. No new outside-scope feature is proposed by this review. D3 explicitly retains its pre-existing REF provenance.

E2/E2b and duplicate-name outcomes remain accepted limits. F338 text-box ranges, F346 legacy form fields and F348 external relationship anchors remain separately owned. No rejected F333 revision 4 source receives approved-provider credit. F353 remains the next provider before F333. Four stalled oracle controls, archive precondition limitations, informative Word A11 and final full/Python/binding/native/CI/three-host riders remain due. The 49-entry baseline remains unchanged and no final hash run was performed by this reviewer. The genuine LOCAL provider gate still requires a clean independent microscope, which this pass does not supply. Return worker ownership through the INT for separate remediation and another independent pass.
