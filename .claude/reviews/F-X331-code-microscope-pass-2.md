# F-X331, code microscope, pass 2

**Reviewer**: Codex agent `/root/contract_337`, independent of implementer `334`.

**Reviewed**: `--working` on `work/f-x331-codex`, HEAD/Base `aee9805920781706ad4b2cf860160edac21dfdab`. Seven tracked files, 2045 insertions and 78 deletions. Complete diff SHA256 `41817510d9419f20e6db1dcb8ac4adfc366b02eff9ed1d8fd58474a71457af2d`. This continuation audits pass 1 remediation and continued applicability of the unchanged feature evidence.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. Pass 1 D1, D2 and D3 are closed on the exact frozen source below. The independent local microscope requirement is satisfied. No final sprint, native or integration acceptance is inferred.

## Defects

Zero defects found.

## Smells

Zero smells found.

## Nitpicks

Zero nitpicks found.

## Finding closure and source review

D1 is closed by the source-coordinate lexer at `crates/rdocx/src/field.rs:15137`. It decodes the accepted quoted escapes and separates words with Unicode whitespace, while retaining byte spans. The scanner rejects ambiguous quote boundaries instead of manufacturing a target. Its UTF-8 span arithmetic follows actual character boundaries. Independent public replay confirms that escaped tooltip/TOC text stays literal, real bookmark operands follow their copy and the U+2003 case retains its separator spelling.

D2 is closed by `reference_instruction_target` at `crates/rdocx/src/field.rs:15205`. It tracks parsed option argument ownership and actual positional operands, including an address after options. The owned local-reference switch consumes its bare operand rather than mistaking that operand for an address. The existing admitted parser remains the authority for other option arities, with no general field grammar extension claimed. Independent cases cover target-after-tooltip, target-after-an-unquoted-local-switch and later tooltip, mixed option order and local links. External anchors stay unchanged and local operands rename.

D3 is closed by the same target selector and its consumer `crates/rdocx/src/field.rs:15880`. Collector and remapper read one decoded target and its physical source span. The remapper no longer searches for a substring through the command. Both leading REF and NOTEREF cases preserve the keyword and spacing while changing only the actual operand. Additional format/entry collisions retain unrelated equal-valued tokens. Generated replacement names remain the existing safe MailMerge allocator values, and an unchanged replacement writes nothing.

The original unique-name allocator, first-copy selection, kept-name reset and header-copy predicate were rechecked against pass 1. Template and Native document product files are unchanged. No new public API, module, dependency, trait or generic is introduced. The concrete private ReferenceWord stores the three facts actually used by collection and patching. No additional panic, OOXML, structural or publication finding was found.

## Frozen identities

FROZEN-PASS2.json authenticates at SHA256 `03fdb04bb47e250f0b814e26a0f074e70d43be539c85b0cb9b49669a2f93583a`. The live branch/HEAD, complete Git diff, every frozen source hash and all358 current source/config inputs were independently checked. Manifest SHA256 is `8b34d4221deaa05e3290011cd201cb5d5f211cd62d470ca0ff9992d11140e293`.

Current product is field `b8a94c86`, template `f8c1710f` and document `075a539d`. Integration is `c1e2ce8a`, plan `a7377dc7`, HLD04 `5e2bc2ae` and HLD10 `718c2bf3`. The approved Q75/Q76/Q77 disposition and retained source limits were read. Original pass 1 and bad source remain preserved. This is a separate review phase after the reviewer's read-only F358 design checkpoint, with no F331 implementation by this reviewer.

## Tests and mutation applicability

The new public test inspects all28 previously independent inputs across versioned, legacy, formatter and rich merge. It asserts both instructions exactly and reopens the actual saved package. Its bad-source run has actual assertion RED:24 wrong observations and4 positive controls. Fixed GREEN passes that assertion, the original126 observations and F329's70-row test. The original126 and F329 functions were independently compared byte for byte with the preserved first implementation and remain identical. The exact44 repins and26 unchanged rows remain in force.

The new13-case reader assertion adds escaped decoded names, Unicode separators, option collisions, flag-before-operand and external ordering checks. The existing reader assertion remains. The bounded library batch actually passes96 tests. After mutation restoration, a fresh Cargo command on the final source passes both reader units and all three public tests. Its exact resolved manifest/cwd, exclusive original worker target, pinned toolchain/oracle/Python PATH, stack8388608 and TEST/DEV opt-level1 are recorded. This is semantic evidence only. Final identified library test binary is `b59b5323`, integration binary `c4cb168f` and Native producer library `d012e16b`. Their retained hashes were checked.

M4/M6/M7/M8 are fresh shipping-source mutations, not promoted old observations. All four logs and receipts authenticate actual child101 with public126 and original reader assertion failures, without compilation errors. Exact original changed-leg sets are7/2/4/2. All eight retained mutation binaries were independently rehashed, and restoration records match final field `b8a94c86`.

M1/M2/M3/M5 retain their earlier authenticated observations. Their precise mutation footprints and ten-line contexts were independently found exactly once in actual final field `b8a94c86` or unchanged template `f8c1710f`. This direct check does not mistake the intermediate M4-phase full hash in the applicability receipt for the shipping full hash. Their unchanged allocator/header mechanisms and all126 equal repaired outputs support reuse. No fresh execution of those four is claimed.

The deprecated fixture helper replacement is applicable: quick_xml0.41.0 source SHA256 `c46448f1` shows unescape_value delegates to normalized_value_with(Implicit1_0,1,resolve_predefined_entity), while normalized_value selects that same operation. Final28 GREEN was rebuilt and rerun after the replacement. Earlier RED/mutant receipts keep their earlier test hash. No old result is relabelled as execution of the final test file.

Formatting, strict rdocx all-target/all-feature Clippy, prose and26 adapter checks pass in retained scoped evidence. All implementation RESULT logs were rehashed against their receipts. No broad suite was repeated by this reviewer.

## Independent public challenges

Own scratch `/private/tmp/s961-f331-micro-code-pass2` uses the frozen read-only Native producer from fixed-review-artifacts, with dependency libraries read only from the original worker target. No Cargo invocation or target mutation occurs. Each compile preflight authenticates the exact frozen source,358 inputs, library hashes, explicit rustc command and own cwd. Rust1.97.1, pinned oracle/Python directories, stack8388608 and opt-level1 are used.

The exact original28-case probe was independently compiled and replayed:28of28 expected second instructions match, with compiler/child exit0. The log is SHA256 `ec8930ab216e8fe4dd0c723c6e0e3ed870392cb894c009d778481f7cc8324ca0`, executable `a1a8e8f589c016176129bee00177b60c2aad6f766a122bb4e75171dfa74592e1`. Its source and witnesses are retained under the reported28 prefix.

A separate eight-case extension across the same four routes adds32 actual observations: external address after a bare local switch and a later option, TOC ordering, XE entry-name collision, uppercase switch, NBSP separation, formatting-operand collision, INDEX options and GOTOBUTTON display-text collision. All32 expected second instructions match and every first instruction remains byte-exact after XML attribute decoding. Source SHA256 is `a31242ba8c807f07c5346aeec400daa20cbe27f715e6772f02f2981e994921af`, executable `4e456578836bacd3e4efe289af74cfd4b1d2af2e999f88882849209ec1c85659`, log `6bb3bd36778316233ce1ee72e887be755f78ff7442afbfb196681b2c86b97abf`. Compiler/child exits0, worker and producer guards true. PREFLIGHT/RESULT/WITNESSES and SHA256.json retain the complete proof. No unobserved or failed attempt receives semantic credit.

## Remaining acceptance and handback

E2/E2b and duplicate-name policy remain accepted. F338, F346 and F348 residuals remain separately owned. F353 still precedes F333, and rejected F333 revision4 is historical evidence only. Four stalled oracle cases, archive preconditions, informative Word A11 and final integrated full/Python/binding/native/CI/three-host riders remain pending. No baseline was re-recorded, and no final hash run was performed in this review. The approved genuine LOCAL provider gate may proceed only through its normal preparation/integration/checkpoint steps. This report supplies independent review, not those steps. No outside finding was confirmed. Worker write ownership returns through the INT to implementer334.
