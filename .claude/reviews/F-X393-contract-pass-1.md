# F-X393 contract closure, pass 1

## Verdict

0 defects, 0 smells, 0 nitpicks. The complete private replay-storage contract
is closed for the proposed scope. This is a full design contract assessment,
not merely template compliance or approval of one bounded readiness proposal.
Root retains the separate plan-approval, claim and Source decisions. No
implementation or runtime authority follows from this review.

The reviewer is an actual nonauthor of this sole plan and its readiness packet.
Read repository guidance, generated/canonical design, HLD and risk instructions,
the sole plan and progress, cited specification sections, readiness HANDOVER,
full source snapshots, 20-group consumer inventory and 78 lexical references.
Current branch is sprint/s96.1, F393 pending and F331 done. Pre-existing F353
and F386 drafts were left untouched. Root granted the exclusive canonical
report-only writer lease. Only this report was written. No Source, readiness
packet, plan, progress, status or prior review changed. No project/controller/
helper import, AST or extracted-function execution, Cargo, formatter, test,
control, Target/process probe, network, cleanup, Git mutation or remediation
occurred. Held trees were not accessed.

The assessed sole plan SHA256 is
`5848108ce2407052108fc4267747c29021a1ed9860eafa9865040d17e2f734b3`.
The drafting Base is c3dc4bfa. P denotes the canonical ignored
`.claude/scratch/S96.1-restart-20261116-1/F393-replay-storage-readiness1`.
Its manifest SHA256 is
`58bc180d0587ed242e5c120a9b04681bfcc98210bacf045ae2d0e2b54b792b74`.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Concrete ownership and callable closure

The plan at :43 specifies exactly two existing storage kinds through one private
TemplateReplay enum: ScopedWordSource or genuinely unscoped Vec. The concrete
bytes and into_bytes signatures at :49 have precise read and consuming behavior.
Lower crates/rdocx-oxml/src/document.rs:5764 already provides as_bytes.
finish_source at :8476 checks the operation and moves source.bytes. The actual
check_source at :7628 rejects a foreign operation anchor. No new lower method,
public binding, trait, generic, Arc-backed carrier, crate, flag or module is
needed. Both variants have actual current callers. The proposed enum carries
real alternative values and replaces the dual representation.

Plan :58 confines bytes to returning the actual existing slice. Consuming Scoped
uses the real finish check, while Unscoped moves its Vec. Construction follows
an actual successful same-operation producer at :60. No empty validation compose,
new reader, Source authority or input role is introduced. Existing replay_program
and replay_program_blocks signatures/Result remain unchanged. Thus operations
promised by the plan have concrete existing or proposed callable entry points.
Public numeric/default/None/setter contracts are inapplicable to this private
storage change and are explicitly unchanged, not omitted public additions.

The alias policy at plan :64 preserves the already checked relative range into
immutable item storage until child collection ends. It retains original-root
parse after child replay. It forbids hidden Source-backed to_vec and loans across
moves. This is a concrete ownership direction that can be implemented by variant
matching and reborrowing. Rust type/borrow/drop compilation is still required.
The plan explicitly returns an actual ownership conflict to design rather than
licensing a clone to make compilation pass.

## Consumer and producer closure

The complete C01 to C20 map at plan :84 agrees with the readiness inventory and
actual lexical uses. C01/C02 replace from_source and the per-item duplicate.
Actual crates/rdocx/src/template.rs:1680 repeats a retained Source solely to
finish its second raw carrier. The initial selection at :1735 and joined output
at :1870 are separate real producers and remain.

C03/C04 cover paired aliases and every scoped/unscoped parent-child combination.
The current scoped restoration at template.rs:1818 composes source ranges, while
its fallback at :1841 restores owned bytes. The new contract keeps that branch
choice, parse order and source-aware restoration, and consumes a scoped child
only when an actual owned fallback no longer needs its retained Source. C05
retains overlap refusal and reverse unscoped splice order. C06 moves the scoped
value through actual namespace closure, callback registration and format_paragraph
at :1894, keeping the separate real unscoped parser/writer branch.

C07 preserves Program gap validation and paid gap composition. C08 retains each
real importer occurrence repeat at template.rs:2047 and first-copy bookmark
policy. C09 retains actual selected table-row composition, using borrowed bytes
for bounds. C10 retains document wrapper, body selector and genuine unscoped
fragment output. C11/C13 keep aggregate/prefix/suffix/required-cell production.
C12 explicitly keeps the first empty-output repeat at :2215 while removing only
the additional from_source carrier.

C14/C15/C16 cover all three staged publication loops at template.rs:3042, :3137
and :3194. Equality borrows before moving the enum. Scoped still invokes the
existing source publisher. Unscoped retains invalidate_model then raw publisher.
Copy binding, unnamed story removal, charts, prepare/reopen, explicit evaluation
drop and final commit retain their order at :3208 to :3236. Caller publication
remains candidate-local until the real final commit.

C17/C18 explicitly exclude genuine paid lower/Native ownership from the repair.
Native document.rs:53974 composes the updated package Source, then repeat/finish
at :53979 supplies independent package bytes while retaining updated Source for
installation. Required-cell parsing at :53882 independently repeats the input
before consuming it into the actual grammar reader. C19 retains actual repeated
importer Source/Bytes handling at :54041, including first-copy references and
actual source correspondence. C20 retains package-authoritative body/section/
namespace selection at :16276. These exclusions are substantive source-backed
ownership requirements, not assumptions that every repeat is redundant.

## Error, XML and resource contract

Plan :70 expressly distinguishes removal of redundant production from preservation
of genuine producers. Its allocation/copy demand and refusal disappear intentionally.
The plan does not falsely promise identical errors for work being removed. Real
bounds, namespace, callback, importer, sticky resource and publication failures
remain, with original first-error order and caller atomicity. No quota increase,
renewed Original/current/Field role or scoped-error-to-raw fallback is permitted.

Existing grammar and qualified owners remain the authority across related stories,
tables/cells/controls/textboxes and nested output. This story changes storage, not
accepted placement. Same byte/raw/namespace/order and saved-member comparisons
are named beside malformed/late-error controls. Schema and actual Word validation
remain final riders. Internal byte agreement is not described as native parity.

Native work units are whole carrier attempts/completions/bytes, not invented lower
allowance, Field demand, eligibility, timing or RSS. Zero representation-only
carriers is an exact proposed acceptance boundary. Genuine-copy saturation and
refusal remain separate controls. Existing successful build/profile/artifact
qualification is required before interpreting those observations.

## Acceptance, dependency and remaining evidence

All twelve A-IDs at plan :139 are mapped. A1/A2/A10 decide storage/backing/work.
A3/A5/A6 decide mixed/nested/context/namespace/callback/coordinate behavior.
A4/A9 protect real importer/parser/package copies. A7 covers each admitted
physical owner and staged publisher. A8 covers real error ordering and atomicity.
A11 keeps actual integrated-provider ancestry separate from design approval.
A12 retains hash49 and the final output union.

R1 to R6 are bounded combined discriminators rather than generic headings:
zero/one/eight storage cases, all mixed storage combinations, zero/one/three real
imports and required cell, same-input public context/formatter routes, real
foreign/namespace/callback/resource/late failures, and related owners/references
through reopen. Named existing regression/integration tests actually exist in
template.rs and integration_test.rs. Mutations challenge restored representation
repeat/clone, wrong mixed branch, removal of genuine copies, skipped invalidation
and early commit. A compile/setup failure cannot count as a semantic kill or RED.

F331 is the actual completed dependency. Plan :129 requires authenticating its
integrated ancestor before implementation. F393 LOCAL at :131 requires A1 to A10,
R1 to R6, applicable regressions, actual mutations, clean independent microscope,
HLD intent and scoped verification on fixed Source. It is not merely an enum test.
F362 remains the separate composed consumer with Program/Item inventory borrowing,
full 18 criteria, hard202, SAMEreaderArc, factory0 and actual source/model/package/
frame eligibility. None is discharged by this contract review or F393 alone.

The HLD impact list covers architecture, packaging, bindings, testing and backlog
intent and requires implementation before freeze. Risk routing preserves source-
bound local regressions plus integrated SDK/Word, installed Python/CLI/typing,
WASM, three-host SemVer, authorized CI, F286 and full sprint riders. No immutable
baseline replacement is authorized. Every actual current-source RED, fixed Rust
borrow/resource/error/byte outcome, meaningful mutation and completion gate is
honestly pending. Those ordinary implementation obligations are not an unresolved
mechanism or permission to certify unavailable evidence.

## Independent authentication

Read-only authentication performed 136 checks over 19956501 bytes with zero
mismatches. It covered all 11 readiness members and exact membership, 17 pins,
all four current full source snapshots, 78 exact lexical references and the
complete ordered 20-group inventory. The assessed plan hash matches the actual
sole file. Historical Source5 run49018 remains attributed historical39c0 copy-
frontier evidence only, with no current-canonical RED or lower ledger values.

Plan approval remains Root's separate workflow action. This review grants no
Source edit, claim, runtime, completion or provider credit. Review ends and the
exclusive canonical report-only writer lease returns to INT.
