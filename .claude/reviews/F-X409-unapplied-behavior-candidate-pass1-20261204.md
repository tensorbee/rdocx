# F-X409 unapplied behavior candidate review pass 1

Independent source review of candidate 1 by a different author. This pass is
ENDED. Verdict: changes required. Defects: 1. Smells: 0. Nitpicks: 0.
Root owns finding registration. This report allocates no Q identifier.

## Scope and evidence

Read the packet HANDOVER first, the full proposal, all forward changes, the
complete helper and writer excerpts, the relevant original providers, namespace
checks, Styles observation machinery and public Native signatures. Both entire
54,193-byte directional patch files were independently reconstructed from all
eight BEFORE and CANDIDATE files and matched exactly. Every MANIFEST member
matched its byte length and SHA-256. Python validation was AST parsing only.
The original test hosts remain additive apart from the disclosed mechanical
private helper operands. The five baseline bodies remain preserved in the
candidate. No candidate code, compiler, test, formatter or helper was executed.
No actual worker source, target, executable, progress or canonical plan changed.

Reviewed input pins:

- Canonical design: 30,358 bytes, SHA-256
  `d79c9008e7808c7ae6b6bf2f67dc1c0df88a1542ca744b78efbb1bf0f0ea2208`.
- Corrected Q2417 proposal 2: 10,620 bytes, SHA-256
  `17c769812ee0c63eed8f01f3c1dfb4134d2820cd8f95e9c63c86446e39b1d2af`.
- Prior contract reports: `f7d4eb53171eea87ba33add0f51280716d1aba24d97ed3c275756d425bb5ddec`
  and `09fd1bae9d4320e0b66b3b12ec1b76d7ee30aa85ef8296d8ee40263f49cbb184`.
- Candidate forward: `a863f02ca2f0b2eea9897692004ee6e846772eed1b418c6ddf4a4e0be3679a93`.
  Candidate inverse: `a0e34d861ebe066a31cc7e6f0e372211e603f75da63eb480978df9b20e6f7b24`.

## Defect D1: insertion can bind an occupied opaque prefix

Citations:
`.claude/scratch/F-X409-behavior-UNAPPLIED-candidate1-20261204/CANDIDATE/crates/rdocx-oxml/src/properties.rs:1290`,
`.claude/scratch/F-X409-behavior-UNAPPLIED-candidate1-20261204/CANDIDATE/crates/rdocx-oxml/src/properties.rs:1307`,
`.claude/scratch/F-X409-behavior-UNAPPLIED-candidate1-20261204/CANDIDATE/crates/rdocx-oxml/src/properties.rs:1217`,
`crates/rdocx-oxml/src/text.rs:856`,
`crates/rdocx-oxml/src/text.rs:31594`,
`crates/rdocx-oxml/src/text.rs:31829`.
Contract: `.claude/plans/F-X409-design.md:168`.

The val-less table insertion branch reserves unbound prefixes only when they
appear in the first header's attribute names. The existing validation loop
consumes expanded descendants but discards their names and declarations. It
also does not reserve prefixes referenced by namespace-bearing attribute
values, which the existing namespace safety machinery explicitly recognizes.
Consequently the candidate can choose a prefix whose preserved use originally
had unknown meaning and give that use Word meaning.

A concrete caller-built Cell MAX carrier is an unprefixed `cnfStyle` under a
local default Word namespace, with a local `mc` declaration and
`mc:Ignorable='w'`, without any binding for `w`. With ordinary no-context Source
replay and typed Some, the header name scan reserves `mc` but omits the value's
`w`. The existing generated-name policy therefore selects `w` and the candidate
adds `xmlns:w` plus `w:val` at the root. The preserved `mc:Ignorable` token now
resolves to Word rather than remaining unknown. An expanded carrier containing
an unbound descendant `<w:leaf/>` has the same problem. Neither case requires
changing the opaque bytes to change their meaning.

The final PropertyReplayContext check cannot repair this loss: it compares
original and destination external uses of the already merged XML. The inserted
local declaration now masks that formerly unknown external use in both scans.
Source with no original context has no such comparison at all. The declared
fresh-prefix policy therefore needs real occupied-name information from the
original carrier, including namespace-bearing values and descendant uses that
would inherit a newly inserted root declaration. Gather it through the same
actual validation Reader, without adding a second validation parser or changing
the counter units. Add Some and None partners for the value-token case and the
expanded descendant case. This is a static source finding, not executed RED.

## Other reviewed contracts

No additional defect was found in the MAX representation, last assigning None
selection, duplicate Some preservation, lower None clearing, Row Start raw-only
domain, or Cell Start retention. The generic raw-slot writer remains unchanged.
PPr keeps strict value decoding and its old missing-val bounds behavior. The
family operand is independent of observer activation. The two table counters
use the existing concrete ledger, including disabled output charging, and the
None path uses local checked counters. Reader errors precede reached charge
errors, and successful reads check accounting before another read. Row storage
uses actual tuple capacity through the existing raw_entries_bytes function.

Source and Publication retain their real role/context/emission operands.
Styles frames surround actual marked writes and assigning None, with the real
expanded-cell consumed endpoint retained by the parser. Public Native controls
use the existing nonoptional setters and Option getters. The Python control
uses actual public append/save/reopen operations and held owners. These are
source assessments and confer no runtime acceptance.

The existing GeneratedWordName declaration field, prefix_len and render reuse
is explicitly disclosed at
`.claude/scratch/F-X409-behavior-UNAPPLIED-candidate1-20261204/PROPOSAL.md:67`.
It reuses existing concrete namespace policy, introduces no external API and is
not an unexplained new abstraction. It still requires explicit inclusion in the
reviewed fifth-file amendment. The current canonical plan and corrected Q2417
proposal do not themselves grant application of this extra visibility change.
The two private counter fields likewise grant no Source permission, allowance
or new retained bank. Their actual target layout cost remains unmeasured.

## Remaining verification and disposition

Smells: 0. Nitpicks: 0. No extra finding is manufactured from pending gates.
All nine new controls are unapplied, uncompiled and unrun. The baseline
controller's BUILD and catalogue observations do not supply semantic RED after
its catalogue STOP. The corrected method recovery is outside this product
review. Genuine five-body baseline feedback, canonical amendment, D1 repair
and independent re-review precede application. A1 to A9, full public inputs,
49 unchanged baselines, layout measurement, actual Source/client evidence and
completion gates remain outstanding. No source fix or remediation was started
inside this review pass.
