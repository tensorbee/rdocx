# F-X295 post-format source applicability, pass 4

**Scope**: only the nine Rust owners changed by the LOCAL controller's actual
owner-format phase, compared with the retained predecessor P3 sources. The
prior full source assessment and R1/R2/R3/R4 closure are inherited, not repeated.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. These are mechanically equivalent
formatting changes. The earlier source review remains applicable to the actual
post-format bytes. This is not a new runtime result or whole-feature approval.

## Actual identities and comparison

The actual receipt is
`/private/tmp/rdocx-s961-f295-local-preparation-3/local-1/FORMAT_SOURCE_CHANGE.json`,
SHA256 `17c0c02e4be0a8c5fd0133fad551c18b71d65b709d88753fcb9c1bcfdf677321`.
Its before map equals the frozen P3 FULL_SOURCE_INPUTS.json exactly. Both maps
contain the same4626 names and differ on exactly the nine listed Rust owners.
The other4617 map entries are identical. The recorded actual format exit is0.
The original P3 full-map SHA256 remains
`f78fa29336a8aff358d882be3637d71625a2e2beffa2a71b3758420a5b8104b8`.
No prior source identity is replaced with the post-format identity.

Each of the nine P3 `source/` copies matches its original manifest/map hash and
size. Each retained `local-1/post-format-source/` copy matches the after map and
size, and its bytes equal the actual corresponding worker file at this audit.
No formatter or compiler was invoked by the reviewer.

| Actual changed owner | Retained/current after SHA256 |
|---|---|
| crates/oxml-opc/src/content_types.rs |4f1444b04dd4b866cb8a8d932b9c238edcd4479fe73e2b80fdbd22e1a526bc93|
| crates/oxml-opc/src/package.rs |693c9b8bde3f3975d458e5d452a3d2f7c85dfbe44454be966e735806295e65ac|
| crates/oxml-opc/src/relationship.rs |5940e9e7b0a1d6b9b8399ff2e8119d5c16d7b852a136ab9e2256e44810d4cc39|
| crates/rdocx-oxml/src/document.rs |935ae8f4f62ee0f7dbaeb1a0a05caabf7647e1bd3f8d2818cfd3352803b615a9|
| crates/rdocx-oxml/src/styles.rs |27b60a11bdcb199e05cb9bd7126a72bb220756d6d13deadb727bc5ab30ad0490|
| crates/rdocx/src/document.rs |b6b8f9493b06e39e3f09d8068fb746c920590c0dc033e55cbf3ec639a37a55de|
| crates/rpptx-oxml/src/notes_parts.rs |9cfd6a34d05220bd0889109f650bd0247c5ff82709bd51341ee117886229fe91|
| crates/rpptx-oxml/src/slide_parts.rs |0170954839e3e78be136346006cfe29cc8409d963af0bbb859fb133e8ffa51be|
| crates/rpptx/src/lib.rs |3719899f13088c71e4fbaf76e6ed4021f5ca06696e5ebf5bde21c2ee1118aa4e|

## Mechanical equivalence

Complete lexical comparison preserves literal and raw-string contents,
comments, identifiers, cfgs, operators, call order, bodies and assertions. It
classifies33 inserted optional commas, five removed optional match-arm commas,
four inserted single-expression closure block pairs and one removed such block
pair. Everything else is whitespace. These are not literally token-identical
files, so applicability does not rely on a false token-identity assertion.

The commas occur at already plural tuple/array, existing argument/import,
struct-field or match-arm boundaries. They do not create a one-element tuple,
change an argument or alter a macro pattern. The removed commas follow existing
block match arms. Each changed closure has exactly the same single expression,
without added bindings, statement, return, error handling or capture.

The non-whitespace closure cases were inspected at their actual source:

- `crates/oxml-opc/src/package.rs:4079` wraps the same two-owned-result tuple in
  the existing `then` closure. The two parser calls, their order and unwrap
  behavior are unchanged, and copies!=2 still executes neither.
- `crates/rdocx/src/document.rs:23363` and23366 wrap the same boolean range
  predicate and owned Error expression. No source/read/lookup stage changes.
- `crates/rdocx/src/document.rs:25423` removes the redundant block around the
  existing sole Self construction. Every field expression, clone order and
  cache reset remains exact. Observation entry precedes the same construction,
  and observation completion still follows it.
- `crates/rdocx/src/document.rs:89916` wraps the same assert_eq expression in
  the existing sensitivity closure. The condition, expected bound, message and
  catch_unwind-versus-direct branch remain unchanged.

The supporting complete per-file token-delta inventory is
TOKEN_APPLICABILITY.json, SHA256
`13c97191d705fbef6224d959a30196c0cd02771d192e37a53cc76652f31cc014`.
The retained source-reading lexical audit script is
format-token-audit.py, SHA256
`b2b1b67d21cba7735f16065c8956a0b3c7264659c41773981711ce1f05aa7b99`.
These are review artifacts, not product tests or a Rust compiler proof.

## Earlier findings and evidence applicability

Actual pass2 SHA256
`86e40b1ab62229c5db254e5a868082629b1971fdb062fc9d718a5659c23ed700`
and pass3 SHA256
`001bea4937a5bb651260408ecdd278a49ac8d366041fc936448841a3bcb2fae1`
remain unchanged and authenticate.

R1's debug/test applicability cfgs and release behavior are lexically unchanged.
R3's original A9 single-query reuse, failed-prefix unknown/invalid partition and
first-error return are unchanged. Neither reader work nor a counter predicate
is added or removed by formatting. The CI and policy sources that close R2
and R4 are outside the nine changed paths and are exact in the before/after
maps. The same single workspace execution, actual selected-outcome parser,
mutation assertions and always-retained raw receipts keep the prior assessment.
No new review of unrelated catalogue recipes or clean source categories occurs.

## Boundary

Zero defects, zero smells and zero nitpicks in this affected comparison. No
worker, source, formatter, controller, state, HLD or canonical review was changed.
Only this private review directory was written. Source comparison and static
lexical work supplied no product execution, compiler or runtime credit.

The running LOCAL cohort belongs to its actual post-format source and identified
producer. Its raw logs, artifact hashes, outcomes and guards must establish its
actual passed prefix or completion separately. This audit neither relabels old
builds nor asserts31 LOCAL completion. All original final functional, numerical,
public, native, schema, typing, package, WASM, hash/pixel, F286/memory and
consolidated-timing obligations remain pending according to their own receipts.

Review pass ends with this file.
