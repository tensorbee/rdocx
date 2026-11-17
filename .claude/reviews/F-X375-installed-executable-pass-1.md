# F-X375, installed executable, pass 1

**Reviewed**: Frozen candidate1, seven Python files and1560lines, protocol,
blockers, source pins, literal matrix and70expanded control obligations.
Read private HANDOVER first and the exact canonical custody copy. This is
independent source assessment, not a runtime/control outcome.

**Verdict**: 10 defects, 0 smells, 0 nitpicks. Candidate1 is not ready for real
Build, Install or Test. No execution approval follows from this report.

Independently checked all13manifest members,136360bytes, against SHA256, size,
physical mode and mtime, with0errors. Manifest is
9e1209e8a6b69559751926545e64ec9064407821c3ed0e9457b019348a5a1399.
Root granted the exclusive review-file lease only. No source, frozen packet,
plan, progress, status or previous report changed. No project import,
helper/controller/function execution, AST parse, syntax check, core control,
Cargo, compiler, installer, venv, runtime, process/Target probe, network,
cleanup or remediation occurred. All counterexamples below are source-derived
and UNEXECUTED. They are not actual REDs or killed controls.

Source citations below use the canonical packet prefix
`.claude/scratch/S96.1-restart-20261116-1/F375-installed-executable1/`.
Root adopted D1 toD10 separately as Q165 toQ174. That adjudication supplies
no correction or runtime qualification of the immutable candidate1.

## Defects

### D1, required dev profile is not constructed by the controller

`controller.py:44`, `controller.py:55`, `protocol.py:271`

clean_env retains only a small inherited allowlist, then installs tool and
Python variables. It drops the prior explicitly controlled Cargo dev/test
profile values and does not add replacements. The actual worker Cargo.toml
has release/release-cli/wasm profiles, with no dev override. capture_outputs
nevertheless requires opt_level1and debuginfo2. On the ordinary clean dev route,
Cargo's default optimization is0and the new extension is refused after the
single permitted build. Root confirmed the intended prior controlled profile
includes explicit optimization1, debug2, debug assertions and overflow checks.
Construct and guard those exact required values in the new recipe instead of
requiring an observation the controller has not requested or relying on an
unqualified ambient Cargo config.

### D2, identity observer timeout loses its actual child outcome

`protocol.py:393`, `protocol.py:395`

observe_identity starts a real ps process and calls communicate(timeout=5).
There is no except/finally ownership path. A timeout or communication error
raises while that child can remain alive and unreaped, without a terminal
receipt. The controller's own identity observer is outside the helper-owned
Maturin group, so that helper cannot supply this missing wait. Every actual
observer child needs bounded ownership, actual outcome and honest unresolved
custody if it cannot be completed. A comment that communicate waits does not
cover its failure path.

### D3, drainer startup failure drops descriptor and pipe ownership

`cargo_shim.py:184`, `cargo_shim.py:185`, `cargo_shim.py:264`

The Thread argument expression removes the spool descriptor from fds before
thread.start succeeds. If startup fails, that descriptor belongs neither to
the unused-fd finally loop nor to a running drainer. Its child pipe is also
left without a drainer/finalization owner. This applies to either stream,
including failure of the second start after the first drainer has begun.
The later Cargo wait cannot substitute for closing and accounting for those
resources. Preserve ownership across the actual startup frontier and retain
the original failure with complete cleanup/capture status.

### D4, delivered boundary notices can pass nonbuild phases

`controller.py:306`, `controller.py:327`, `controller.py:333`

Fault/notice validation runs only when build admission exists. During prepare,
install or test, a SIGUSR1 delivered after the final helper handler restoration
sets notice.noticed without raising. There is then no next child launch to
reject it. The final sigpending check is false for an already delivered signal,
so the phase can return0with remote_notice true. This violates the declared
pending-only route's requirement to reject an unauthenticated notice outside
the helper interval. Validate delivered pending state at every phase boundary,
including the final helper-to-terminal interval.

### D5, authenticated fault meaning is not bound to its recorded bytes

`controller.py:95`, `controller.py:98`, `controller.py:109`

validate_faults obtains a full row with one read, then reopens the path to parse
its value. A path replacement between those operations can pair the first
file's row/hash with the second file's nonce-valid fault meaning. The global
first-fault path similarly has separate row, stat and content reads without
binding the parsed content to that row and opened inode. The current validator
can therefore accept a substituted record rather than reject the promised
path/fd substitution case. Retain and validate one actual byte observation
with its descriptor/path identity and recorded hash. This is the explicit
S20record-integrity obligation, not a claim of hostile same-uid signal-sender
authentication.

### D6, unreadable OUT_DIR descendants are silently omitted

`protocol.py:168`, `protocol.py:175`, `protocol.py:258`

os.walk uses its default error suppression because no onerror handler is
provided. A descendant directory can pass lstat/type checks but fail scandir,
for example with no readable contents. Its name remains in the parent listing
while its own membership and files are omitted from tree_rows. The repeated
snapshot can omit the same subtree again and compare equal, allowing incomplete
recursive output capture. Propagate traversal errors and require every declared
directory to have a complete observed inventory before transaction commit.

### D7, Unicode text splits valid Cargo JSON before parsing

`protocol.py:186`, `protocol.py:192`

str.splitlines recognizes Unicode separators beyond the LF framing used by
the source Cargo reader. A valid compiler-message JSON string containing a
literal U+2028orU+2029is split inside the string, and the first fragment is
rejected as truncated JSON. The complete raw spool was valid. Iterate exact
Cargo line delimiters while retaining their raw offsets and CRLF bytes. Add a
literal valid diagnostic discriminator rather than treating this as malformed
Cargo output.

### D8, direct wheel edge accepts unexplained surviving stage bytes

`controller.py:241`, `controller.py:244`, `controller.py:252`

When the wheel extension equals the archived original, an existing stage is
archived with no byte comparison or source-backed state qualification. Its
path is then explicitly allowed by the post-build scan. Thus an arbitrary
surviving stage at the expected basename can pass, even though a legitimate
unpatched survivor must contain the original bytes and a retained Patched
survivor must correspond to the wheel payload. Require the actual survivor's
byte/state edge on this branch too. Merely archiving unexplained bytes does
not discharge post-Maturin current-witness closure.

### D9, bridge discards required saved packages and stage facts

`bridge.py:130`, `bridge.py:135`, `bridge.py:140`, `bridge.py:141`

The bridge computes first and second saved bytes in memory, performs assertions
and then discards them. facts returns only package payloads, and the final JSON
contains booleans. It retains neither the30saved output packages nor the45
input/first-save/second-save fact sets required per interpreter by proposal1
PROPOSAL.md97. A successful child log cannot reconstruct those observations
for independent review. Persist the actual packages, complete literal facts
and their raw/result bindings with honest output ownership and failure status.
The bridge remains a read/save/reopen consumer, without dirty publication.

### D10, literal child bytes are searched outside their associated marker

`bridge.py:102`, `bridge.py:105`

Semantic marker IDs/child attributes are checked, but literal raw-child bytes
are counted over the entire main part. A marker using another lexical spelling
can satisfy those semantic checks while its exact expected literal occurs only
in an unrelated XML comment or another location. main.count still returns1.
This does not prove the required literal belongs to the associated marker
subtree. Bind each literal raw occurrence to that qualified marker's actual
source interval while preserving namespace context. Whole-part preservation
through save does not establish that the original occurrence had the required
association.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Checked boundaries and outstanding work

All70unique expanded obligation rows are retained and marked UNEXECUTED.
The34original plus30closure rows expand C25to seven frontiers. C08correctly
uses source-closed version cap0and S04, with no old cap1permission. The18core
checks invoke actual parser/archive/write/ZIP/full-row functions and disclose
their primitive scope, zero child waits and lack of full-row control credit.
No fake stream, process, race or installed result is claimed. Their authored
scope is not the missing full70carrier. The missing carrier is honestly named
work and is not counted as an extra defect in this report.

The two metadata, tree and single rustc role design, CARGO/PATH distinction,
one build token, drain/wait/archive-before-replay order, real Cargo status,
fresh dependency copies and strict old-current comparison are recognizable
in the actual code. The remote hook checks the exact nested helper code,
globals and qualname, delegates only its currently installed handler and uses
pending state outside it. That source structure supplies no executed race
qualification. The helper remains the sole group TERM owner.

The four-phase scheme explicitly requires new Root grants and dynamic
postprepare/postinstall adoptions. Q162correctly labels direct rustc/Python
probes as source-semantic with individual PID/raw/status/waits UNOBSERVED.
Pinned official Maturin distribution correspondence is kept separate from
source-build reproducibility. The bridge's public getter routes exist, and
its complete-package comparisons are distinct from setter publication.
No additional defect was identified in the standalone interpreter-facts body,
the stated primitive-control scope or that bounded evidence labeling.

Fix the numbered source defects in a separately frozen successor and repeat
independent assessment. Syntax/import qualification, all genuine process,
stream, notification, signal and race controls, complete binding/config/Target
closure, generated installed metadata admission, fresh resource proof and
exact phase execution grants remain pending. No build/install/test authority
follows from static inspection or a future core18pass. All compiled mutants,
scoped gates, preparation/integration, typing, schema, Word, hash49, SemVer,
hosted CI, F286 final resource/suites and sprint final gates remain due.

Review ends and the exclusive canonical review-file lease returns to INT.
