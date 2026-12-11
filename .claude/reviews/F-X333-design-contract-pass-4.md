# F-X333 design contract review, pass 4 continuation

**Reviewer**: independent Codex agent `contract_331_333`.
**Reviewed**: custody draft revision 4, sha256 `8922b3402569feb1854040baf3c1e5dc007968d6d27863815f821eba40844107`.
**Verdict**: 2 defects, 0 smells, 0 nitpicks. Revision required, not approved.

This continues the stopped claude pass without impersonating its reviewer.
The original partial record remains in custody. `DESIGN/` means
`~/rdocx-temp-custody-20261112/s961-f331-f333-design-1/`. `RUN/` means
`/private/tmp/s961-f331-333-codex-c4/`. The companion F-X331 continuation records
the Base, shared evidence authentication, toolchain, authorized semantic profile,
external oracle stall and exact successor integration exclusions.

## Reconstructed source and completed evidence

The export is `git archive 36456f3d`, whose crate sources equal the prior
review's F-X320 Base `049d7aad`. F-X331's revision 3 and revision 4 scripts were
applied, then `f333r3-apply-rdocx.py first_story`, `f333r3-apply-oxml.py` and
`f333r4-apply-oxml.py`, followed by rustfmt. The composed hashes are:

| File | sha256 |
|---|---|
| `rdocx/src/field.rs` | `8c89de277a06a52c140afc2d0adae56104b21037bac89fad74fdd1e9e81fe527` |
| `rdocx/src/template.rs` | `24954cf6299655ee997acecd5c34e4afdf9b13fc2f8267c9eb1aca43c680d9c2` |
| `rdocx/src/document.rs` | `b184c76213ca1a50d24c69b2ea8fd9f5427050b363484a3c85192d16130f7fa1` |
| `rdocx-oxml/src/text.rs` | `48206dd92bb8f2474f3f06fdef05b675c61c3090b667338c26517e018bab398b` |
| `rdocx-oxml/src/document.rs` | `e977ff875f04e190a08ac0554787836bd7d18f945e3118f61939aec256d56d1e` |

The original 126 probe legs match `DESIGN/r4/logs/comp-probe.log` exactly.
The full augmented probe process exited 0, but its extra legs print results.
That exit is not a semantic pass for the refusals below. The independent paired
control probe also exited 0 and supplied the explicit counterexamples and
positive controls recorded here.

The composed product source was checked against its frozen snapshot after the
probes and is unchanged. There was no product repair in this review. Commands,
source/artifact/log hashes and restored source identity are retained in
`RUN/completed-review-evidence.json`, `RUN/optimized-logs/comp-probe.log` and
`RUN/optimized-logs/comp-credit-controls.log`. The extra probe source remains in
`RUN/tree/crates/rdocx/tests/fx331_333_probe.rs` and `RUN/credit-controls.rs`.

## Defects

### D2, complex credit still disagrees with the importer on entity-spelled instruction text

`DESIGN/F-X333-design.md:122` promises that the complex instruction derived for
credit is the form the importer writes. The two implementations do not agree
for XML entity references. Compare
`DESIGN/r4/proto/comp/oxml-document.rs:14994`, which unescapes a whole instruction
text span, with `DESIGN/r4/proto/comp/field.rs:15374`, which records individual
Text-event spans. The importer also records CData at line 15385, but its
fallback at line 15403 does not collect GeneralRef events.

The prior reviewer's PHS shape was reproduced as a picture header holding
`{{ title }}` beside a complex `HYPERLINK` field. Its two instruction elements
contain these exact XML text contents:

```xml
<w:instrText xml:space="preserve"> HYPERLINK \l </w:instrText>
<w:instrText xml:space="preserve">&quot;Loop&quot; </w:instrText>
```

For two items, `CX-PHS-split-hyperlink` refuses atomically with
`invalid template: a rendered field needs more work than the template admitted`.
It should render 5 under the plan's copied-story contract. A paired unsplit
complex instruction using the same `&quot;` spelling also refuses. The same
instruction using literal quotation marks in `w:instrText` renders 5, as do
unquoted split and unsplit complex instructions and the quoted simple-field
form. These are equivalent instruction values with different XML event
representations, so the whole-element derived copy is not proof of agreement
with the importer's event-span edits.

This retains D2's violated invariant from pass 3, matching the actual copied
complex instruction, on a different input representation. It is not closed by
the original split REF legs passing. Reconcile the importer and credit contract
for the complete instruction event stream, then retain entity-spelled and
literal-spelled positive controls without allowing unrelated REF credit to
mask the shortfall. The observations do not establish a native Word outcome or
authorize an allowance increase that hides the mismatch.

### D3, the credit reader treats a switch inside a quoted tooltip as active

`DESIGN/F-X333-design.md:122` promises F-X331's whole-word slot rules. The
tokenizer at `DESIGN/r4/proto/comp/oxml-document.rs:15047` splits on whitespace
without tracking quoted words, and the switch lookup at line 15079 therefore
sees a switch token inside a tooltip. F-X331's reader groups quoted words and
does not select that token.

`CX-PQUOTE-switch-inside-tooltip` uses a relationship-free header holding a
scalar beside this simple-field instruction:

```text
HYPERLINK \o "tooltip \l NoteMark" \l NoteMark
```

`NoteMark` is defined in a footnote referenced from the repeated body range.
Every copy therefore renames that note bookmark, giving a well-formed shape
without a kept first-copy name or another REF interval to supply its credit.
The composed render refuses atomically with the named ledger error above,
instead of rendering 5. With a plain tooltip, no tooltip, or the real switch
placed before the quoted tooltip, the otherwise identical input renders 5.

The credit reader selects the tooltip's `\l` and fails to derive the actual
renamed interval. Make its quoted-word policy agree with the importer and
F-X331's reader, preserving the non-reference tooltip bytes. Keep both switch
orders and the no-kept-name positive control so a kept interval or another
field cannot conceal the mismatch. The INT must register this new finding
under the standing sprint intake ruling.

## Smells

None found.

## Nitpicks

None found.

## Other extra legs

PDEL, with a deleted instruction piece between ordinary pieces, renders 5.
PXP, a REF instruction crossing two paragraphs, renders 5. PSN, a bookmark
name split between instruction elements, renders 5. These results close the
interrupted shape observations only. The cross-paragraph probe reports no
field evaluation, so this review makes no new evaluation or native parity
claim for it.

## Remaining required evidence

The INT directed the pass to end once a composed defect was observed. The old
controller was interrupted before its mutation campaign. The following remain
explicitly unverified in this continuation:

- Render kill sets N1, N2, N3, N6, N11 and N12 on this reconstructed Base.
- The normal composed unit-test run. Its build was interrupted without a result.
- N5 and N10, including N10's final-cut reference-slot unit test. The final cut
  adds a distinct target case and must not be confused with the earlier comp
  test.
- The composed bounded integration and full regression binaries.
- The hash harness on this reconstructed successor. No baseline was changed.
- The four external oracle cases described in the F-X331 continuation, and all
  final integrated/native riders.

The original review's N7 render observation and N3, N6, N9, N11 and N12 unit
observations remain attributed historical evidence. They were not rerun or
silently promoted to a current complete gate. Revised source must rerun affected
checks and finish the still-required evidence before approval.

Correctness, contract closure, panic boundaries, OOXML event representations,
evidence provenance and structure were examined. No additional smell or
nitpick was established. This pass returns to the INT for a separate remediation
phase and does not patch the reviewed product.
