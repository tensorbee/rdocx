# F-X362, controller6 component controls, pass 1

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

Actual independent static review. The reviewer authored neither classifier nor this harness or its fixtures. Read the packet HANDOVER first, controller6 pass2, complete harness, literal fixture arguments and expected matrix, all24 coverage entries, declared staging subcases, input pins, inherited applicability map and nonclassifier boundaries. Only this report was written. No import, AST execution, script/control execution, Cargo, runtime, process/target probe, Source change, policy, cleanup or commit occurred.

Packet citations below use prefix `.claude/scratch/S96.1-restart-20261116-1/F362-controller6-controls-proposal1/`.

## Defects

### D1, bind the execution inputs to the granted packet manifest

`run_component_controls.py:90` authenticates the manifest file's hash against the Root grant, but never validates the consumed `INPUT-PINS.json` against that authenticated manifest. At `:95` it directly reads that file, then uses its own mutable local hashes to admit classifier, catalog, protocol and fixture bytes at `:96` through `:103`. The expected classifier hash supplied to `load_pure_classifier` at `:99` comes from that same unbound pin file. The manifest contains an `INPUT-PINS.json` member at `MANIFEST.json:46`, but the harness does not consult it.

A drifted pin file and correspondingly drifted local fixture/catalog/classifier bytes can therefore satisfy these runtime checks while the granted manifest and harness hashes stay unchanged. There is no later check tying the bytes actually used to the frozen packet. Root's separately required full authentication before launch does not make the harness's subsequently read pin bytes an authenticated expected value. This breaks the proposed exact-packet execution boundary and permits component receipts for different inputs under the original grant. The import-count check at `run_component_controls.py:66` is not a substitute for exact classifier identity.

In a distinct frozen successor, authenticate INPUT-PINS bytes against the grant-authenticated manifest or a fixed grant-bound digest before trusting their local hashes. Bind every consumed classifier/catalog/protocol/fixture to that authority and parse or execute the same verified bytes. Keep failure-receipt authorization separate from input qualification so a valid receipt-writer grant can preserve an input-drift failure without executing the components. Add a discriminating metadata-drift control that retains the original manifest and changes the pin/fixture pair, requiring rejection before classifier execution. No actual drift or altered execution is claimed here.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Fixture and sensitivity assessment

The34 literal cases are synthetic component premises, not observations. The expected matrix distinguishes four deciding Q134 cases from both-reject regression guards. The four deciding arguments target whole-envelope omission, unrelated installation after a selected branch, an old nonterminal event after that branch and an unrelated installation followed by terminal Err. The success prefixes include the mandatory pipeline intervals. The old primitive projection is supplied identically to both classifiers, including the extra old primitive in C14c, so that deciding expectation does not rely on a historical-projection mismatch.

Whole-envelope omission exercises the actual old bypass. Isolated omission of preparation or branch after entry is correctly expected to fail in both versions. Matched normal/forced closure and terminal Err during preparation or after selection are explicit positive component premises. Synthetic historical Ok0 is disclosed and does not replace controller6's actual frozen historical first-Err constraint. Static tracing supports the intended expected differences. This review supplies no executed old5 admission, new6 rejection or passed-control result.

The harness calls the exact two proposed classifier versions on separate JSON copies, checks input immutability and asserts both expected outcomes. Deciding cases additionally require old protocol validity and new UNKNOWN with invalid protocol. Ordinary expectation receipts are persisted before the expectation assertion at `run_component_controls.py:125`. The summary explicitly disclaims actual Source, primary, test101 and provider/final acceptance.

ALL24-COVERAGE accounts for pending scope instead of declaring all controls complete. C15c has no invented staging-to-inventory ancestry. The additional nested ancestor-positive gap under C04 remains explicit. Saved-path-before-pop and unrelated-false rejection are distinct from that missing positive. The actual parent table and first-Result/projection constraints remain unchanged.

## Inherited evidence and scope boundaries

The inherited map identifies seven bounded exact scopes and three nonidentical current scopes. Exact record and handler/persistence-suffix applicability is separated from whole main/outer identity. Historical controller4's actual synthetic results and completed tool wait are attributed evidence, not a new execution by this reviewer. Earlier failed attempts remain preserved. No OS signal, real I/O fault, source, artifact or child acceptance is inferred from the memory providers.

C21 current stage sensitivity and C24 current compiler/archiver sensitivity remain pending because those scopes differ from controller4. The proposed later memory or small scratch-I/O work is unimplemented and unauthorized here. C18 actual test101 and actual compiler-reported-output preservation retain their separate real runtime requirements. These disclosures are coherent and do not supply fake completion.

The proposed component execution grants no Source/process/target authority and requires explicit scratch receipt-writer permission plus a new empty output directory. No controller/helper/project import or actual primary appears in the harness. Only pure classifier bytes are proposed for later in-memory execution, subject to D1 and a new exact grant. Root's actual tool wait and persistence authentication remain separate. The proposal's bookkeeping and historical applicability cannot authorize execution themselves.

## Frozen identities and pending work

Independent hashes match manifest `fbc95cf10a80df39c172b0163bd8deb6735af86b51e771a4048305fc2c3c8f24`, harness `a75ae7fef4439da52d4f4ecfd75123850e26963c309e54454a3785bfb389ab27` and fixture file `84fe7c4f1b8c58c7d78920df531a719daf010ccac46b62540f4bf6da83dde9e6`. These bounded identity checks are not Root's full packet/pin authentication.

No component execution is approved by this failed pass. Preserve this packet, correct D1 in a separately frozen successor and obtain fresh independent assessment and Root authentication before any component grant. All actual controls remain unexecuted here. Historical39c0 Source4 remains separate from current integrated source. Desired Ok0 and actual Err/101 failure, full F362 draft/unclaimed status, borrowed carrier/hard202/SAMEreaderArc/factory0, all original criteria, genuine LOCAL/provider and every scoped, implementation and final sprint gate remain pending. Review ends and ownership returns to INT.
