# F-X288, production carrier preflight, pass 1

**Reviewed**: source-only preparation at `/private/tmp/rdocx-s961-f288-production-implementation-1`, including the complete controller, actual Root execution paths, all case rosters, predecessor export, source/tool/contract pins and semantic controls. No controller or child was executed.

**Verdict**:1 defect,0 smells,0 nitpicks. This report assesses recorder readiness, not product correctness or runtime qualification.

## Defects

### D1, a post-child guard failure discards the actual child receipt

`/private/tmp/rdocx-s961-f288-production-implementation-1/controller.py:68`

The child has already completed and its raw stdout/stderr have been written, but constructing its receipt calls `guard()` at71 before appending the receipt at72. If a source, tool, contract or tracked-input guard fails after that child, construction raises. The outer exception path at144 then writes a stop reason and final guard result, without this child's argv, actual exit, timestamps or raw-log hashes in `children`.

The controller correctly stops dependents in this situation, but it loses the very child outcome needed to distinguish a command failure from a custody failure. The prepared contract promises actual child exits and before/after guards for failed attempts as well as successful ones. Preserve the completed child receipt even when its post-guard fails, with a recorded failed guard and nonqualifying stop. No source drift, tampering or actual failed child is asserted here. This is a reachable recorder error path in unexecuted code.

## Smells

Zero.

## Nitpicks

Zero.

## Not found

- **Input and source admission**: zero additional findings. Actual Root paths resolve to the declared worker and predecessor export. Both complete4,440-file maps match. All ten packet members, the fixed tool hashes and the adopted contract/review hashes match. Git Base and tracked membership are separately checked. The predecessor archive matches the real Base Git blobs, with only the literal semantic controls appended.
- **Artifact admission**: zero additional findings. A nonzero build stops before artifact selection. A unique actual Cargo compiler-artifact event admits the libtest executable, which is retained and hashed. Exact listed membership is checked, with a fresh process for each case and a pre-call retained-binary guard. No old-artifact fallback is present.
- **Case semantics**: zero additional findings. Three predecessor cases require actual exit101, their post-setup readiness marker, the intended assertion text and one failed test. Twenty-one candidate cases require actual success and one passed test each. New-symbol checks are excluded from the genuine predecessor bodies. Candidate tests' missing frame-rule discriminator is recorded separately in the implementation microscope, not hidden by this recorder assessment.
- **Configuration and stop behavior**: zero additional findings beyond D1. Each phase is separately invoked, fresh attempt directories are exclusive, configured compiler overrides are rejected without printing their values, and the declared stack budget is8MiB. Source guards surround each actual command. A failed command or unexpected case outcome stops the phase. Check, predecessor, candidate and lint phases do not automatically grant one another a lease or a pass.
- **Scope and claims**: zero findings. The controller records ordinary dev/test functional scope, not optimized performance, RSS, native parity or final union acceptance. Expected predecessor/candidate exits are predictions, not actual observations. Original failures and source identities are retained.

## Exact pins

MANIFEST SHA256 `86081160e6f110f8bc9958020cb7dd8fe4615184a38a68b107faf61ca10c85ef`.

SOURCE_INPUTS SHA256 `a77a760fbb437c3018e25d99e4bef6b38303e26ae948f7c027737ae83bfde32e`.

Controller SHA256 `35c2684c3db8a9b5cef3024e3a9b1a82aaf9b3087c57fdcb2cf3f9fc0e1ac6b7`.

CASES SHA256 `c80717d7bc360501242e113a923b5ee060e8660d13cae559553c869a15ebf40f`.

Literal semantic controls SHA256 `2596c71c22b3e0ac4f2e95e4301f7724adf657ad0f070bcc7515b3d30441cbc2`, present byte-identically in both source trees. PREDECESSOR_SCOPE SHA256 `1156505628ff6e217b4c8d1148810992a50b99588b38b27fa1dcdbde6bda0855`.

All phases remain unexecuted. No build, import, control, measurement, schema validation or native action was performed by this review. Original7/native0.5pt, public lifecycle, type/runtime, full integrated and resource/calibration gates remain pending. Return to Root for separate remediation and scheduling.
