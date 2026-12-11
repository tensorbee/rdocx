# F-X378 late allocation fixture classification, pass 1

## Scope and evidence

Independent affected review of the E-LATE-ALLOCATION test precondition and existing checked allocation path. This reviewer authored neither the F378 tests nor the allocator/product implementation. The preceding Q118 design-author task ended before this review. This report does not review or approve that amendment.

The frozen test source is the F378 worker's `F-X378-product-impl1-20261127/document.rs.before`, SHA10b6db94440cf874cc31e63e3ad51e5d2bcc34957c75e7c42360986fba50dae1. The partial document is745b13c51b094edcb47d1c84503b01786229dba8994bceb215fb3dad66c9dfc2. Existing production references below use canonical document.rs SHA b128429f7dfafbcf39b737f9dff8aa1fb1cc31527ae30928d07596bcf6efe136 and field.rs SHA9535e0df39615c09f6d47f2e4c1e2fdc09021b3fa78ae0abfe51563ac6be9dc0. The original20-member partial-source packet was authenticated in the preceding read-only applicability/design work. The earlier21-member baseline capture was authenticated during the completed baseline classification preparation. No evidence was rewritten here.

Actual baseline output records SETUP, ADMITTED unexpectedly and FAILED for this row at `../rdocx-s961-f-x378-codex/.claude/scratch/F-X378-baseline2-capture1-20261127/03-BODY.stdout:117`. Actual partial-source output records the same sequence at `../rdocx-s961-f-x378-codex/.claude/scratch/F-X378-partial-semantic1-20261127/attempts/F378-BASE-20261127T111653Z-c46b1feb/03-BODY.stdout:117`. Neither stream captures the post-setup main relationship inventory or preserved-ID state. Actual observation is an unexpected successful public import, not a measured allocator bypass with MAX still present.

## Defects

### D1, test setup does not establish preserved MAX at the tested allocation boundary

Suggested existing-owner registration: Q-S961-INT-1126 under F378, subject to INT disposition. This is a test-precondition defect, not a supported production allocator finding.

The fixture injects rId4294967295 into an already opened host's raw package, adds an unused real target/content type, then calls the document's normal `to_bytes` and reopens it. It never asserts that MAX survives the setup save or is preserved in the reopened main owner. Citation: `../rdocx-s961-f-x378-codex/.claude/scratch/F-X378-product-impl1-20261127/document.rs.before:62308`, especially62321-62322. Its later predicate accepts any error containing exhaust at62336-62341, so it also fails to bind the intended late owner-specific allocation site.

The actual checked allocator is maximum-plus-one. It first checks capacity, obtains the maximum numeric rId for the actual owner and uses checked addition. This is not lowest-free allocation. A genuinely retained MAX refuses another allocation. Citations: `crates/rdocx/src/document.rs:7386` and `crates/rdocx/src/document.rs:7496`.

An original package open establishes the preserved relationship set at `crates/rdocx/src/document.rs:7075`. Directly adding the fixture's MAX to the opened package does not establish it as an original preserved ID. The unchanged-main fast path refuses a newly added nonpreserved relationship at `crates/rdocx/src/document.rs:30322`. Canonicalization includes unreferenced nonpreserved relationships in its semantic ordering at `crates/rdocx/src/document.rs:30613`. Its fresh cursor derives from preserved numeric IDs at `crates/rdocx/src/document.rs:30667`, then records and applies replacement IDs at `crates/rdocx/src/document.rs:30680` and `crates/rdocx/src/document.rs:30691`. The unused injected relationship fits that nonpreserved path. Thus the fixture's intermediate document save permits deterministic renumbering before the tested import.

This is a source-level causal diagnosis of the invalid precondition. The actual logs do not instrument that internal save or reveal the concrete replacement ID. They do not support claiming a runtime-observed post-setup MAX or production exhaustion failure. Both original failed epochs must remain intact.

## Bounded remediation recommendation

Construct the exhausted input as an original OPC package. Fully save the ordinary populated host first, open those bytes as `OpcPackage`, add MAX and its real unchanged target/content type, then directly serialize the package with the existing `f378_package_bytes` helper. Open those bytes normally as Document. Do not pass this modified package through an already opened Document's `to_bytes` before normal open. The established exhaustion fixture at `crates/rdocx/src/document.rs:85444` already uses raw OPC serialization followed by normal open, specifically85461-85463. The existing F378 helper is at `../rdocx-s961-f-x378-codex/.claude/scratch/F-X378-product-impl1-20261127/document.rs.before:60914`.

Before the public import, assert the actual main-owner relationship MAX, its exact target/type and its membership in the normally scanned preserved-ID set. Obtain that set from normal open, without editing identifiers, injecting allocator state, forcing an error or adding a quota. Preserve the real populated destination, selected input, public General operation and all existing source/destination atomicity snapshots. Keep all32 rows and every downstream deciding predicate. This correction supplies no product change.

Keep a selected header requiring fresh physical copying, with source and existing destination payloads distinct so equivalent-part reuse cannot evade the intended work. Bind the actual checked main-owner error exactly:

`rich mail merge relationship allocation failed for /word/document.xml: relationship id range is exhausted`

The existing `copy_fragment_part` call must return before the main relationship allocation at `crates/rdocx/src/field.rs:6596` and `crates/rdocx/src/field.rs:6615`. The owner-specific wrapper is at `crates/rdocx/src/field.rs:6623`. Its checked callee uses the real owner allocator at `crates/rdocx/src/document.rs:35286`. On that same qualified source and input, an actual observed exact wrapper establishes by control flow that the prior copy call returned before this failure. A generic exhaustion substring cannot establish that boundary. No new runtime observer, mock or second copy is needed.

The corrected fixture has not run. Its future admission, exact first error, fresh-copy prerequisite and complete rollback remain required observations. If a genuine earlier mandatory failure wins, retain that outcome and reclassify the unmet late-boundary setup rather than treating it as this intended late control. This report supplies no corrected semantic RED/GREEN, LOCAL pass, provider completion or final acceptance.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Verdict and end

1 supported test-precondition defect, 0 smells, 0 nitpicks. The existing allocator's checked MAX behavior is supported by source, while actual MAX after the faulty setup and the corrected future error are unobserved. No source, plan, scratch, fixture or execution artifact was changed. No native/helper/allocator/fixture execution, target/process inspection or Git mutation was performed. Only this assigned report was written. END releases the report-only lease after prose validation.
