# F-X358 Math current checkpoint2, applied pass20

**Reviewed**: Q2317 narrow compiler remediation from frozen CURRENT1 to CURRENT2. Exactly four redundant ampersands are removed from one existing Math source carrier. Updated WIP restoration/preservation and current metadata were inspected.

**Verdict**: 0 defects,0 smells,0 nitpicks.

## Frozen scope and authentication

Read `.claude/scratch/F-X358-Source16-namespace-implementation-20261203/CHECKPOINT-MATH-CURRENT2-20261203/HANDOVER.md` first. P below means that immutable packet. Its5037-byte HANDOVER has SHA-256 `0e84fedd3a906286f8f1302d31455ae4291fa3772783d79176a60cbb794cbddf`. Independently authenticated all141 array manifest members and all48 input pins. The35447-byte manifest has SHA-256 `6312823a226311f9655482f8eb9a69d06277b95119a5df77240b71a9e2c81b2a`.

M means P/math.CURRENT.rs,322645 bytes SHA-256 `14711def543d2b467f300c9f4671b09cb48120dbc820582d2ce019f1095d1475`. The approved canonical remains2022288 bytes SHA-256 `b6d15df8f8c236e35d94a43b0620099b3476b43c6df3816bce5fb08a7a98bb73`. Worker remains work/f-x358-codex at HEAD/Base11b52ba62cc2a321667e669f3afc8729e813ef3a. Independently rehashed full7807 tracked bytes/modes, actual NUL index, source355/config29/HLD5 against this frozen checkpoint. All match.

The actual failed predecessor is Root21268/wait a9af13, outer1 and CHECK child101 in10.410767seconds, released after Root postauth a5cb8e. Authenticated its owner, END, ROOT-AUTH and final-manifest pins. ROOT-AUTH records eight E0308 messages at four unique callsites, duplicated across the checked library/test configurations, and two warnings. That failure is preserved compiler feedback, not semantic RED. No new compiler result was observed by this review.

## Defects

0.

## Smells

0.

## Nitpicks

0.

## Exact affected source proof

Regenerated the complete CURRENT1 to CURRENT2 forward diff in memory and matched P/math.SINCE-CURRENT1.diff. The only changes are `&properties` to `properties` at M7017,M7075,M7085 and M7094, in the fPr, limLowPr, limUppPr and accPr calls. Independently confirmed the complete current file is exactly four bytes shorter and inverting those four removals recovers the original whole CURRENT1 Math bytes.

Those locals are already borrowed arrays/slices. The substantive math_current_leading signature at M6881 still accepts `&[Property<'_>]`. No helper signature, selected property value, argument order, allocation, counter, branch predicate, parser, writer or assertion changed. Other existing callsites retain the borrowing their concrete local operands require. The correction addresses the actual four compiler callsites without adding a wrapper, generic, clone, favorable fallback or test-only production dependency.

All other12 CURRENT source carriers are byte exact to CURRENT1. The entire CURRENT1 Math test module is also exact, including the four unrun component controls, constructor controls and prior assertions. Existing69 namespace bodies therefore remain unchanged. No selector, old expected value or failed-body tail was removed.

Actual pass18's source assessment was0 defects,0 smells and1 historical-provenance nitpick. Actual pass19 independently resolved that evidence wording with0 defects,0 smells and0 nitpicks. Their source/review identities and operative corrected evidence remain preserved in the authenticated input ancestry. This pass carries the unchanged Math13/current/cache assessment through the exact four-token delta rather than re-auditing unchanged component logic. Neither earlier static review nor this correction predicts a compiler PASS.

## Updated WIP restoration and omission proof

P/MATH-CURRENT1-WIP58-RESTORATION-20261203.json preserves the separate restoration after the actual failed CHECK release. The Q2317 pre-edit acknowledgment records restored text74e471a6, document46661764 and Math78069fcd before the four-token fix, with the current canonical and before/ACK progress identities. No older constructor WIP image is substituted.

Independently compared both updated text/document BEFORE-WIP-REMOVAL images with CURRENT1's updated beforeimages. They remain byte exact, retaining the prior nine enum-boundary corrections and generated-cache work. CURRENT2's AFTER images equal its actual stopped CURRENT source. Regenerated both whole removal and restore inverses and matched their hunk content exactly. The58 saved function records are unchanged. A fresh independent name census across191 tracked Rust files finds zero remaining references to that omitted set. Only the same56 text and2 document definitions are temporarily omitted, without an active entry/publisher deletion or stub.

This is the expressly selected early type-feedback boundary. After the next actual Root CHECK and postauth release, validate the current AFTER images and restore the exact updated beforeimages immediately under the separate continuation grant. Preserve intervening remediation. The all13 full beforeimages and restore obligations do not supply completed handwritten current/read coupling.

## Pending evidence and return

Root still owes actual current source/method/configuration/environment/tool and released GLOBAL/SAME qualification before its separate exact max1 all-target CHECK. All four new component bodies remain unrun. Full Source17, all three root consumers, remaining cache publishers/transports, prior map/fact holds, original revision read context, whole-prior Ruby installation, M1-M16, HLD/client/provider/resource and final gates remain explicit debt. The historical failed source, method and execution remain immutable. No warning waiver, linking, body result or provider completion is claimed.

Only this report was written. No source, progress, plan, method, status, target, runtime, formatter, process, network, held/stopped-task or evidence input was changed or invoked. The independent affected pass ends here with0 defects,0 smells and0 nitpicks.
