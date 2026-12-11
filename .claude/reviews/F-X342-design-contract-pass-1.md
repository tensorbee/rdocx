# F-X342, design contract pass 1

**Reviewer**: independent Codex agent `/root/contract_334`, invoked by the Codex INT.
**Reviewed contract**: canonical draft revision 2, SHA-256 `0cf5dfa966cf61a5e118b8eabf0b95907f2633b9e91de24dfff7b926f632ae14`.
**Verdict**: not approved, 2 defects, 0 smells, 1 nitpick.
**New outside findings**: 0. The two defects concern the proposed F-X342 contract itself.

Read the custody HANDOVER first, then the revision 2 contract, original
prototype, probe/mutant records, `codex-r2` receipts, canonical workflow and
design command, risk routing and the cited preservation/spec sections.
The INT's adopted Q1 A, Q2 B with F-X355, Q3 A with the actual K4 limitation,
Q4 S and Q5 B are binding decisions. This review does not reopen them.
F-X354/F-X355 remain separately registered and unimplemented scope.

The only canonical write is this report, under the INT's explicit brief writer
handoff. No source, plan, status or commit was changed. Scratch probes are
verification evidence, not shipping implementation or remediation.

## Source and evidence identity

`C/` means `~/rdocx-temp-custody-20261112/s961-f342-design-1/`.
`R/` means `/private/tmp/s961-f342-contract-c1/`.
Frozen prototype citations below name the complete files in `C/proto/`, not
current canonical line numbers:

- `text.f342.rs`: `314ef2ba37212ffb35beeebcc94e4c2fab9403ecb40163c9010eaf27a67e2e90`.
- `paragraph_properties.f342.rs`: `2f9c8f812382823fc88e1faf19d0ef7f293a05befdef34b7e3ca61744a9d40ff`.

Base is the declared `353320b4` export, with the same 18 F320 expectation
re-pins in both designer trees. Native `document.rs` is
`d5a4e632e4826a7c85a743afcdfefc15901b87b73b2f18232bda50acba7fe388`.
I independently rehashed all 358 retained input files in each export against
the preflight sources. Only the intended two oxml files differ between trees.
I also rehashed each new lib/regression log and identified artifact, parsed
the actual named outcomes, and compared them with the retained outcome files.
`R/REUSE-AUTHENTICATED.json` records this authentication.

The paired broad evidence is applicable to this declared design Base and
prototype. It is not a claim that a future integrated claim Base is qualified.
Both drivers used the same toolchain, locked/offline/jobs 2, stack 8388608,
TEST/DEV opt-level 1, explicit manifests, authenticated cwd and exclusive
targets. TEST fingerprint profile is `6149052263147086101`, with matching
features and rustflags. No timing, RSS or native-application acceptance follows.

## Defects

### D1, rebuilding retained start tags corrupts legal producer attributes

`C/proto/text.f342.rs:30794` creates a fresh start tag and
`C/proto/text.f342.rs:30806` pushes each retained raw Attribute into it.
`C/proto/text.f342.rs:30818` then serializes that tag. This converts attribute
delimiters to double quotes while retaining a literal double quote that was
legal inside a single-quoted value. It also normalizes unrelated spacing and
quote spelling. The contract at `.claude/plans/F-X342-design.md:86` and its
declarations-only A9 at `:132` do not authorize changing producer attribute
bytes or turning a successful save into a refusal.

The decisive valid XML attribute is `producer='a "quoted" &amp; b'` on a
retained property child that also declares WordprocessingML `w`. The helper
emits `producer="a "quoted" &amp; b"`. This is malformed XML, not merely a
different equivalent spelling.

Fresh public observations on the same input:

| Consumer and input | Base | Prototype |
|---|---|---|
| Public `CT_Document::from_xml` then `to_xml`, retained `w:opaque` child with that attribute | Attributes valid, reparses | Returns bytes with invalid attributes, reparse fails |
| Same, retained modeled `w:tabs` carrier with that attribute | Attributes valid, reparses | Invalid attributes, reparse fails |
| Native `Document::from_bytes`, `add_paragraph("tail")`, `to_bytes`, opaque child | Saves and reopens | Save refuses, `invalid story XML: position 30: attribute key must be directly followed by` the required separator |
| Same Native sequence, tabs carrier | Saves and reopens | Same refusal at position 28 |
| Single-quoted plain value and extra producer start-tag spacing | Preserved by the oxml writer | Quote delimiters and spacing change in addition to namespace removal |

`R/public_probe.rs`, `R/public-base.log`, `R/public-proto.log` and
`R/PUBLIC-CONSUMER.json` retain the four public oxml comparisons.
`R/native_probe.rs`, `R/native-base.log`, `R/native-proto.log` and
`R/NATIVE-CONSUMER.json` retain the three public Native comparisons. Both
consumer pairs compile and exit 0, explicitly reporting caught product errors.
Those process exits do not turn the reported defective results into GREEN.

Recommendation: remove only the targeted namespace attribute's physical byte
span while preserving all remaining producer bytes. Do not solve this by
escaping/reformatting every other retained attribute. Add Base/fixed public
tests for single/double quotes, embedded opposite quotes, escaped values,
unrelated whitespace and retained descendants, with the same-input atomic
save behavior and namespace checks. This is within the adopted F342 scope.

### D2, retained paragraph borders bypass the adopted child rule

`C/proto/paragraph_properties.f342.rs:2353` selects the retained border carrier,
merges it at `:2357`, then writes its raw bytes at `:2367` without the helper.
The tabs branch immediately below does call the helper at `:2378`.
`crates/rdocx-oxml/src/borders.rs:515` returns the unchanged retained raw bytes
when the selected border is unchanged. Thus this is an actual retained-child
publication route omitted from the repair, not a speculative producer shape.

The same public oxml and Native probes use a normal accepted paragraph border:
`w:pBdr` declaring WordprocessingML `w`, with a `w:top w:val="single"` child,
under a part root that already binds `w`. Base and prototype both save and
reopen, retaining the redundant declaration on `w:pBdr`. The Native probe
includes the ordinary later `add_paragraph("tail")` model edit. Exact XML is
in both `native-*.log` files.

This contradicts the all-retained-property-children scope adopted in
`.claude/plans/F-X342-design.md:218`, the consumer rule at `:102`, and the
three-write coverage claim at `:86`. It is separate from F355's later restored
paragraph scopes: this fixture has no local rebinding or late restored scope.

Recommendation: include the retained border carrier publication route under
the same narrowly qualified Word-binding rule and preservation contract.
Add ordinary and scoped border controls, unchanged/edited selected borders,
duplicate retained carriers where admitted, and foreign/rebound namespace
controls. Keep border child order, retained producer payload, Source behavior
and source work accounting intact. Do not broaden into unrelated border edits.

## Smells

0 smells.

## Nitpicks

### N1, provider review status is stale

`.claude/plans/F-X342-design.md:116` still describes F-X334 as in contract
pass 3. Its canonical plan is approved revision 4
(`.claude/plans/F-X334-design.md:3`, `:9`). Reconcile the provider contract
status while retaining the distinction between approved design and actual
implementation/claim readiness. The historical F334-free probe observations
must remain labelled as such.

## Applicable successful evidence and limitations

The authenticated new whole lib runs contain 1231 named outcomes per tree.
Base exits 101 with 1217 passes, 1 expected re-pin failure and 13 ignored.
Prototype exits 0 with 1218 passes and 13 ignored. The only outcome difference
is `document::tests::fx320_story_editor_writes_only_needed_namespace_declarations`.
Its 61-row Base assertion differs at exactly 2 A10 and 16 A20 rows, as the
designer records. Every other outcome and ignore reason is equal.

Both new whole regression commands actually exit 0 with 2533 passes, 7 ignored
and no failures. All 2540 named outcomes and ignore reasons agree. The lib
artifact hashes are `73e041d9` and `e6b52ef1`, regression hashes `9132111c` and
`b65f240f`, with full identities in the authenticated receipts. The driver
retains the expected Base lib failure rather than masking it as a pass.

I re-parsed original custody logs: both oxml lib runs have the same 1319 passing
outcomes. Both integration runs have the same 591 passes, 2 failures and
8 ignored across 601 outcomes. The failures are the retained export limitations
`legacy_forms_and_building_blocks::cross_consumer_render_fallback_before_empty_assignment`
and `public_authoring_conformance_harness::sanitized_public_authoring_fixture_passes_every_conformance_stage`.
These are historical observations, not new full integration executions or
passes for the two failures. Original interrupted lib/regression attempts stay
partial. Formatting the preformatted prototype through pinned rustfmt stdin
exactly reproduces both formatted sources. An initial authenticator comparison
included rustfmt's filename banner, failed its own comparison, and was corrected
to stdin without changing any source. See `R/HISTORICAL-AUTHENTICATED.json`.

The original 120-leg probe and every-part strip comparison are applicable to
their recorded inputs. K1, K2 and K3 have distinct actual observed differences:
52, 16 and 2 legs. K4 changes zero of those 120 public observations. I do not
call it killed or equivalent. The new fresh-export direct guard challenge
confirms unchanged bytes with no emitted frame and with a foreign-Word frame.
No new K4 mutant was executed, so its public discriminator limitation remains.

The independent direct challenge uses a fresh `git archive 353320b4` export in
`R/tree`, exact formatted prototype files plus an appended test carrier in
the existing text file, and exclusive `R/target`. Absolute manifest and cwd,
toolchain 1.97.1 before pinned oracles, locked/offline/jobs 2, stack 8388608 and
TEST/DEV opt-level 1 identify the run. It completes two observation functions
with actual exit 0 and explicitly reports the malformed XML from D1.
`R/CHALLENGE-RESULT.json` records source, carrier, log and artifact hashes.
The test artifact is `f5143ca7728bac7130d6f51a81903caeeb8b2d16a425ffbb66812089dea54506`.

The paired public oxml/Native consumers link read-only libraries from the
authenticated designer Base/prototype builds. They do not write either
producer tree or target, or share a Cargo target between trees. Their producer
DEV library profile is `13102132197713293438`, matching across Base/prototype.
This is distinct from the direct test profile. `PUBLIC-CONSUMER.json`,
`NATIVE-CONSUMER.json` and `CONSUMED-FINGERPRINTS.json` retain full producer and
consumer artifact identities. Each pair uses identical carrier source and
compiler options with only the identified producer dependency paths changed.

## Intentional harness delta review

Independently authenticated retained Base/prototype parts have complete hashes
`ad275d2e793fadbea37ca8c4a8d02890cae85caa0ff4326432e61f582ec148d0` and
`6195cb0de18fabeb6b01fdef8d5c2a3ca6ffe434bd0e0e6d3cc851b43548e2bb`.
The 33157-byte Base part equals the 32873-byte prototype part after removing
exactly four WordprocessingML declarations from `w:tabs` start tags. No other
byte changes. The retained literal check exits 1 on this single declared
`feature_showcase:word/document.xml` delta, with the other 48 entries matching.
The unchanged current baseline has 49 entries and SHA-256
`a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb`.
No baseline write or fresh final harness execution occurred in this review.

`.claude/commands/verify.md:135-142` permits a declared expected delta matching
the design contract, while unexplained or undeclared deltas fail. This precise
retained four-tabs change is accounted for as intentional here. Literal exit 1
remains distinct from reviewed expected-delta accounting and from any final
full-gate claim. D1/D2 block approval regardless. Revised-source sample deltas
must be authenticated again and every additional delta reviewed explicitly.

Claim-Base re-pin, revised-source RED/GREEN, independent microscope, scoped
completion, final integrated verification, Python/CLI/WASM and native/Word
riders remain due under their actual contracts. No broad or external suite was
rerun solely because this review was invoked. End of independent pass 1.
