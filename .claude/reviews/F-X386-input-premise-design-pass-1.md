# F-X386, input premise proposal, pass 1

**Reviewed**: Frozen unexecuted proposal2 for the Native aggregate and its
offline classifier. This is a bounded correction assessment, not Source2
application, F386 contract approval or runtime acceptance.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

The reviewer is an actual independent nonauthor of this Root-authored proposal.
Read its HANDOVER first, both complete patches and proposed files, exact edits,
pins, actual Source1 lower parser and retained runtime rows. Review remained
read-only during CP49 capture. After custody adoption and the preceding writer
returned, Root granted the exclusive canonical writer lease for this report
only. No Source, proposal, classifier, plan, progress, status or prior review
changed. No project/controller import, function or AST execution, Rust, Cargo,
formatter, control, process/target probe, network, cleanup or fix occurred.

P means `/private/tmp/s961-f386-input-premise-proposal2`. T means the frozen
`.claude/scratch/S96.1-restart-20261116-1/F386-probe-work-restart1` tree.
R means `.claude/scratch/S96.1-restart-20261116-1/F386-probe-runtime-restart1`.

## Defects

### D1, both changed premise helpers retain a later call with the old arity

P/PROPOSED-comparison.rs.txt:33050 changes qualified_input from four arguments
to five, adding a distinct modeled-presence Boolean. Its original/edited calls
at :33099 and :33100 are adapted, but the later literal destination call at
:33218 still passes only case, action, destination_body and destination_presence.
That call cannot compile against the new signature. The required modeled
destination expectation already exists as left_modeled_presence or
right_modeled_presence in the enclosing case tuple. It must be selected for the
actual Reject or Accept destination and passed explicitly.

The same omission exists in the second consumer. At
P/PROPOSED-classifier.py.txt:66, premise now requires four arguments. Initial
original/edited calls at :79 are adapted. The action loop at :94 still selects
only action/raw presence, and :113 still calls premise with three arguments.
If this later branch were reached, it would raise TypeError and leave an
unqualified classifier frontier. This is a static consequence, not an observed
Source2 compilation or classifier execution.

Adapt all three lexical callsites in each consumer, carrying the independently
hardcoded raw and modeled destination expectations from the literal left/right
matrix. Do not infer either expectation from an actual resolved result. Retain
the actual comparison/resolution calls and every raw, modeled, destination,
atomicity, count, reopen and repeat-comparison assertion unchanged.

P/HANDOVER.md:9 promises that the entire Rust suffix beginning with
literal_original remains byte-exact. The retained suffix contains the stale
destination call above, so that blanket preservation requirement cannot survive
the necessary fix. Correct the scope explicitly: permit only the required
destination expectation plumbing/callsite edits in that suffix while preserving
the actual operations and assertions. Preserve proposal2 and its whole inverse
as failed static history rather than repairing the frozen packet in place.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Correct source fact and retained assertion strength

The proposed raw/model distinction itself is supported for the existing
self-closing literals. T/crates/rdocx-oxml/src/text.rs:9301 maps an empty Word
rPr event to IgnoreEmptyProperties. CT_R parsing initializes properties to None
at :10339, and its Empty branch at :10513 deliberately omits that ignored
property without installing a modeled owner. By contrast, a nonempty Start
event maps to Properties at :9312 and assigns Some through the scoped parser
at :10366. Paired empty tags are a distinct path and are not covered by these
self-closing fixtures or this correction.

Actual Source1 empty_a and empty_b literals at comparison.rs:33084 and :33085
are self-closing. Bold inputs have raw and modeled presence. Absent inputs
have neither. These explicit-empty literals have raw presence with modeled
absence. Proposal2's case matrices reflect those facts independently, without
changing any literal fixture, lower parser, equality rule or shipping behavior.
The parsed bold/Text checks and complete destination snapshots/assertions remain
present. Separating the two input expectations is not permission to erase the
raw imported owner or weaken later destination preservation.

The classifier's framing function remains byte-exact. Its new modeled input
expectation is consumed alongside the original raw expectation. Once D1 is
fixed, the same explicit distinction must also reach the later literal
destination qualification in both consumers.

## Actual frontier and authentication

INT reports that actual Source1 session70109 returned2 and was actually waited,
with check0, build0, list0, selected test101 and five clean waits. Retained
R/inner/OFFLINE-CLASSIFICATION.json records UNQUALIFIED_FRONTIER at row74.
P/F initial comparisons and expected revision routes were reached, with bounded
Accept mismatch observations and later rows retained. The first E-P edited
input premise then fails before that case's comparison. R/inner/case.log:4750
to :4753 records comparison.rs:33064 with parsed Bool(false) against true.
The retained E-P input row independently shows a qualified physical rPr and
parsed properties None. This supports the setup correction, not a complete
six-case collection, current canonical admission or full feature RED.

Independent read-only authentication checked all nine proposal members and
eight pinned inputs, with153 checks over8009708 bytes and zero mismatches.
Both complete forward edits and whole inverses match, all five literal fixture
declarations are exact, and the classifier framing prefix is unchanged. The
claimed byte-exact post-input Rust suffix is also exact, which preserves the
unadapted call and explains D1. Root's complete actual runtime/source/archive/
current-witness authentication is separate from these bounded checks.

Proposal manifest SHA256 is
`2aa7593cb903b530bd540b2c3b8db32a66a7232c302a2bb6ea65704f255e02a6`.
Unapplied proposed Native SHA256 is
`4a14c7dfcacae580a8f2e430498bd9e1f1967fd54c6be23b31d50780a1ddb41b`.
Unexecuted proposed classifier SHA256 is
`c0cfeba37251f286f83c5a850c378de22643cd6e2f8e7cecfe40e0651d4f035d`.

Source1 and its old packets remain unchanged. No Source2 write or execution
authority follows. A corrected frozen proposal needs fresh independent review
before application. Any later same-tree target reuse must preserve Source1
runtime artifacts and its595archive/538current union before overwrite, capture
new Source metadata and use a distinct reviewed protocol/grant. It must never
share that target with another physical tree. F386 remains draft and unclaimed.
Persisted-provenance closure, complete six-case evidence, current-source and
public consumers, meaningful mutants, scoped/integration and all original
schema, Word, hash49, F286, SemVer and final sprint gates remain pending.

Review ends and the exclusive canonical writer lease returns to INT.
