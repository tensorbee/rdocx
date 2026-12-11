# F-X375 tests-only Source assessment, pass2

## Verdict

0 defects, 0 smells, 0 nitpicks. Pass1 D1 is addressed by the Source2 tests at
all six actual setter directions and the saved-row route. This is an
independent tests-only Source assessment, not a product microscope, fixture
admission, compilation, semantic RED/GREEN or approval to execute.

W denotes `../rdocx-s961-f-x375-codex`. P denotes
`W/.claude/scratch/F-X375-tests2`. Read HANDOVER first, the entire current sole
approved plan, actual pass1 report and all1241lines of the three complete
owned blocks. Also read all three Source1-to-Source2 patches, scope, consumers,
owned inverses and actual current Native/lower/Python setter paths.

Current sole plan SHA-256 is
d655b30917f18ae49a31da8e16503fcf875c6cd4dcbf1134dc66d997b3f6bc41.
Source2 HANDOVER is
680476b8cf3460c0af0dc8a2acdd279cda0ad0b50ab1e1d3527e30082295c5f9.
Source2 manifest is
f06da56cb1d40850602a2f319c744863bf88abae1094a32f9191d50038053555,
with30members. All30members and all25immutable Source1 members directly
match their recorded SHA/size/permission-mode/mtime. The first ad hoc metadata
comparison mistakenly compared permission-only modes to full file modes and
was corrected to the manifests' mode convention. No Source or evidence file
changed and this comparison supplies no runtime credit.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## D1 closure and discriminators

`W/crates/rdocx/src/table.rs:3815` creates actual parsed group controls C0-C6
at all four boundaries0/1/2/3. The neighboring raw layout has two controls
sharing one raw ordinal and other controls after one or two raw children.
The premise checks exact parsed control count, coordinates and raw ordinals
before calling any setter. Qualified serialization then checks complete tag
identity/order, whole control payload, raw bytes and root sentinel.

`W/crates/rdocx/src/table.rs:3919` invokes the actual checked span or omission
setter, then asserts fixed literal coordinates, shifted right raw ordinals and
raw/control/cell sequence. It invokes the actual inverse setter and asserts
its different literal tie result. The existing selectors at4012 and4102 call
this controlled roundtrip for span, leading and trailing respectively. Both
directions therefore reach actual publishers. The helper-only test at4181 is
retained as a separate control, not used as a substitute for setter evidence.

The literal span expectations coalesce boundaries1/2 and require right control
ordinals2/3, then move the whole following boundary to2 on narrowing. Leading
omission coalesces boundaries0/1, offsets right ordinals by two raw children,
and keeps those controls leading on restoration. Trailing omission coalesces
boundaries2/3, adds two to the right ordinal and moves terminal children after
the restored cell. Equal-ordinal C2/C3 order and complete C0-C6 payload order
remain explicit. These assertions reject helpers-correct/callers-raw-only
repair, omitted control shifts, missing ordinal adjustment and wrong insertion
ties without requiring a new admission or classifier.

The lower parser actually records both cell position and raw-before ordinal at
`W/crates/rdocx-oxml/src/table.rs:3093`. Its unchanged boundary emitter at244
interleaves controls at the stated ordinal and preserves equal-ordinal storage
order. The proposed empty `w:group` controls have explicit parsed premises.
This static source check does not establish their actual runtime admission or
schema/application qualification.

## Actual public saved and installed consumers

`W/crates/rdocx/tests/integration_test.rs:53608` constructs the same finite
controlled row in a real package, checks its seven parsed controls and literal
initial serialized order at53664, then uses actual Document/table_mut setters
in all three modes. Edited save/reopen checks exact coordinates at53718 and
full qualified order/tag/control payload. Restoration is applied to that
reopened public document and saved/reopened again, with insertion-tie checks
at53767. Unknown raw child bytes, unrelated paragraph and complete control
payload are retained. The serializer observations are independent of private
helper success and use fixed literal expected values, not two readers agreeing
on an unspecified result.

`W/crates/rdocx-py/tests/test_core.py:25831` derives actual saved control facts
from qualified row children. At25862 it opens the actual Native-produced
controlled span input, calls public span2 and None restoration, and checks
literal control coordinates, payload and full sequence after saving, including
fresh reopen of restored output. At25878 it consumes both edited and restored
Native leading/trailing artifacts through actual Python open/read/resave.
There is no invented Python omission setter. Original direct/nested/footer
physical owner, positive/negative coordinates, unrelated table, held/fresh
handle, same-count property and first-refusal controls remain intact.

Existing Python binding `W/crates/rdocx-py/src/table.rs:1137` still resolves
coordinates and actual owner before staging, uses the checked Native setter,
and distinguishes count-changing Conservative publication from same-count
property adoption at1158-1168. No new scalar coercion, public API, cross-owner
selection or revision behavior is introduced by these tests.

The optional Native fixture writer uses create_new for six original raw and
nine controlled input/edited/restored artifacts. They are future artifacts,
not evidence now present. Actual execution must bind the Root-supplied
exclusive directory, exact fixture bytes, source/artifact/profile and logs
before installed Python consumes them. Existing-file, malformed-control,
unsupported-call, missing fixture or setup refusal is unqualified setup, never
semantic RED. No fixture directory was accessed in this assessment.

## Scope, inverse and retained limits

Direct unique removal of each complete owned insertion, including its separator,
recovers full original Native table b850604983eb827ca7134b8d3728402fc099cc3999733807cc772d8a0c4b8e4b,
integration312e2f249adce22f3acb23db4138ab4652423a95240377685d2c156ecc2883ba
and Python63b9bab7cd9d030a0eb9dda72a7dc314e907588d0f2bbd3c24802e6643b83fbf.
Thus product helpers/classifiers/setters and every old body in these carriers
remain exact. The tracked catalog contains5131records with5128other paths
reported unchanged. Root owns the independent whole-tree authentication,
which this review does not impersonate.

The current three-argument private insertion helper remains callable. The
future fixed-only before-boundary argument control is explicitly due after
product introduction. A missing-API compiler error cannot qualify Base RED.
Original raw one/many and unequal-width controls, helper interleaved-storage
and equal-ordinal controls, zero-cell old tie and full-table partial-candidate
whitespace refusals remain. Candidate validation and final assignment still
occur at Native table2244-2245 and2337-2338. The new tests change none of
those first errors or partial-publication semantics and make no universal
atomicity claim for document accessor cache invalidation.

No F293 finite-admission or strict-omission change, F376 merge/context fix,
F379 inherited-numbering fix, new module/binary, lower serializer or baseline
change is included. Grammar premises, Rust types/borrows, positive membership,
actual valid-premise Base RED, fixed outcomes, compiled mutants, installed
binding versions and provenance, scoped/HLD/microscope/integration and all
schema/Word/typing/Source/resource/hash49/CI/SemVer/F286/full-verify final debt
remain pending.

Only this review file was written. No repository/controller/helper import,
script/test/formatter/Cargo execution, Source edit, target/process probe,
status mutation, cleanup or commit occurred. Review ends and ownership returns
to INT for the next separately authorized lifecycle phase.
