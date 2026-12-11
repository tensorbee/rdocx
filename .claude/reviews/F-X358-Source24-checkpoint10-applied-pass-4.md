# F-X358 Source24 checkpoint10 applied pass 4

Independent applied audit of the sealed INTERFACE-CHECKPOINT10-CORRECTED packet. Verdict: 1 defect, 0 smells and 1 nitpick. No source, progress, plan, runtime, compiler or target change was made.

## Findings

1. D1, new mask traversal undercounts actual reached metadata visits. `.claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT10-CORRECTED/SOURCE/crates/rdocx-oxml/src/text.rs:19217` traverses each canonical physical row to construct its mask but charges only token initialization at line19221. The distinct traversal of child rows and their physical references at lines19224 and19225 likewise charges only token entries at line19227. Consequently zero-token rows and zero-token child references execute the new walks without a visit charge at those seats. The later canonical selection charge at line19236 measures a different traversal and cannot cover an earlier failed prefix. The adopted requirement at captured `canonical.md:9939` includes every actual pending-row and physical-reference visit, and `canonical.md:9840` requires reached range/path visits before sticky refusal. The source-derived WORK-EXPECTATIONS mask schedule repeats this omission. Add charges at the executing row/reference seats with checked sticky merging and update the prospective formula and a real zero-token control. Do not add allowance or infer work from a later successful walk.

2. N1, unused binding in the new canonical-row selection loop. `.claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT10-CORRECTED/SOURCE/crates/rdocx-oxml/src/text.rs:19235` binds `run` but the body uses only `physical` and `path`. Replace the unused binding with `_` or an equivalent direct pattern. This is a static source observation, not a claimed compiler result.

Smells: 0. No other defects or nitpicks found in this bounded increment.

## Evidence and boundaries

Read HANDOVER first and authenticated its supplied SHA256. Authenticated all41 actual manifest members using the real top-level array of path/bytes/sha256 records. Applied the CP9-to-CP10 diff in memory to the three BEFORE images and obtained the exact SOURCE images. Applied the inverse in memory and recovered all three BEFORE images exactly. Compared the captured CP9 and CP10 inventories: only text.rs, content_control.rs and document.rs differ among7807 tracked and355 source entries. Config29, HLD5, filesystem/index modes and index stages match. Authenticated all23 prior whole-body pins against their actual immutable source bytes, with22 unchanged and only the adopted Q2172 exception.

Inspected the new Simple wrapper's pending ownership and old body/register Result frontier, all three actual result constructors, paired opening/interior/closing geometry, actual prepared and fallback closing observations, canonical physical/token references, nearest-child exclusion, CT_P and SDT constructor indices, temporary SDT logical rekey, None callsites and the four new complete control bodies. The old terminal End supplies the fallback close, with no EOF or Empty closing invention. The Q2172 ordinary comparison uses the actual Empty event's namespace scope while retaining the unbound-prefix refusal and old SDT/overflow regions. Existing CP9 production inspection is inherited only for unchanged bytes.

The disclosed prebuilt-child, ordered deferred conversion and splice-survivor joins remain unimplemented proposed work. They are not reported as new defects, and this audit supplies no provider, G1, LOCAL, compilation or runtime acceptance. The packet's new controls remain unrun. Return to Root for registration and a separate remediation phase.
