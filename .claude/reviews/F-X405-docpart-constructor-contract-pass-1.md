# F-X405, DocPart constructor contract, pass 1

**Reviewed**: Q1991 append to the sole F405 plan, one file,6217 added bytes and33 lines. Canonical sprint branch and both delivery records retain F-X405 in-progress. Independent bounded contract review, no implementation or whole-story qualification.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Scope authenticated

Current plan1755383B SHA-256 `49434cd22d69c5ed3da549fc3934170d4246ed0d6641d9aadb754186908a507a`. Its complete1749166B prefix remains SHA-256 `cec1dda213b83058e63a2de9a5c39cff65638fe4a445dcb20b73cbb6724484e0`. The Q1991 section begins at `.claude/plans/F-X405-design.md:24492`. Reviewed it against operative D2/Q1810/Q1815 root and original-input contracts and actual ordinary source in worker rdocx-s961-f-x405-codex.

## Contract and actual closure assessed

The gap is concrete. `crates/rdocx-oxml/src/glossary.rs:369` currently creates one fixed w:docPart wrapper, validates declarations/doctype, calls parse_doc_part with None at375 and clears source_span. The actual fragment-backed Native create calls that constructor at `crates/rdocx/src/building_block.rs:537`. Its earlier metadata-body/section guards at518 remain before selected original acquisition. The separate dependency-free constructor caller at492 is not silently granted fragment ownership by this amendment.

The proposed one doc-hidden public companion exposes an actual existing cross-crate construction need. The existing public glossary module at `crates/rdocx-oxml/src/lib.rs:14` supplies its public path without another export identity. Sharing one substantive private optional-parent implementation preserves ordinary from_body_xml's signature and algorithm, with a real None mode and a real inherited Native mode. The replacement API at `crates/rdocx-oxml/src/glossary.rs:387` mutates an existing entry with different retained wrapper/source obligations and is not an equivalent constructor. No dummy instance, new trait, generic, module or input factory is needed.

The actual parse continuation already exists. parse_doc_part accepts capture at `crates/rdocx-oxml/src/glossary.rs:1089` and passes it to parse_doc_part_body at1186. The latter creates WordParseContext with that same capture at2106 and calls the actual Body reader at2107. Its Empty branch also keeps its existing zero-demand admission at2119. Passing Some(parent) reaches these concrete consumers without a second Reader, output-derived account or fabricated Source role. The resulting properties/raw/current/original Body fields remain the existing parse algorithm, with the ordinary constructor's source_span=None disposition applied after success.

The inherited wrapper production is selected at its actual first namespace seat: one pending w:docPart BytesStart, the original fixed xmlns:w/W_NS append through the existing checked preescaped API, then emission of that SAME Start event. Remaining fixed docPartPr/docPartBody, supplied content and closing bytes retain their original spelling/order. The result cannot be a debit on a dummy carrier followed by regeneration. The ordinary None branch retains exact old bytes and validation/parse behavior. This constructor never acquires or finishes its borrowed parent and checks sticky refusal after successful parse before returning an entry.

Error priority is explicit rather than overclaimed. A refused new inherited declaration can fail before later validation or parse, so an unreached malformed-content error is not credited. With a clear adequately funded parent, the old declaration/doctype and body parser errors retain their order and payload. Fixed operands do not require a manufactured dynamic arithmetic-overflow test. No partially parsed entry is installed, no failed namespace push is appended, and ordinary candidate-local allocation behavior is not misrepresented as universal rollback/OOM protection.

D2 already selects the original XML Arc roster, same-package post-write retention and shared original host-plus-fragment collector. `crates/rdocx-oxml/src/document.rs:6527` already accepts actual borrowed original XML Arc handles. The new constructor therefore needs no fresh acquisition API and cannot credit its supplied generated content. The root keeps original acquisition before clone and owned finish before commit. B639 remains original self Staging extraction, and the distinct replacement sibling retains its separately selected purpose-bound root obligations. These are contract dispositions, not claims that all Native root migrations are already implemented. The current ordinary B353 source still needs its previously acknowledged coherent migration and is not certified by this new constructor.

The amendment explicitly counts this additional public Rust companion for HLD10, external clients, three-host SemVer/F321 and the complete F405 inventory. It does not confuse it with F358's eleven coordination callables or add a public state/type, Source role, quota, flag or binding API.

## Acceptance assessment

The selected local controls distinguish actual ordinary/inherited success bytes/models, real original-parent custody, zero-input wrapper refusal, cumulative paid-prefix sticky refusal, genuine nested Body reader work, clear-parent old error payloads and the actual Native create acquisition/finish/commit chain. Independent replacement and extraction positives remain required. Roster identity/classification/lifetime and six deliberately invalid factory literals remain the existing D2 obligations, with no rewritten healthy substitute or new parse solely for metadata. These are meaningful prospective controls, not observed results.

## Defects

0.

## Smells

0.

## Nitpicks

0.

## Limits

No source, plan, progress or status changed. No compiler, formatter, runtime, target, executable, controller or probe was used. Public availability, coherent roster/root implementation, HLD/API/client checks, independent applied review, actual LOCAL/provider ancestry and all existing final gates remain pending. This pass closes only the bounded Q1991 constructor/root contract assessment. Review phase END.
