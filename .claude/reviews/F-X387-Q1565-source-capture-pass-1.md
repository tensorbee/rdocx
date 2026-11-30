# F-X387 Q1565 source and capture affected pass 1

Defects: 2 in capture metadata. Shipping/test correction defects: 0. Smells: 0. Nitpicks: 0.

## Scope and provenance

Independent bounded assessment of Source6's two-slot expectation correction and focused FIXED capture2. I authored neither. Read both handovers, actual source delta, canonical piece order, unchanged lower classifier and active helper/payload bindings. Authenticated Source6 handoverc60af52d, all14 payloads under9ef938e509b8e638f8309c82930e902ed85836f01e1df892ff3148572630f699, comparison6afc8b6a7401f89a0f16870df8adc6fb782c5cb9caef68e67f662884ea2c174c and all11 capture payloads underd16a09fd0246d88570b615829111ffd8bf7d3a92e1ca6e7f1bb528b47a52dcce. All7109 worker inputs,30 configuration pins, Root7617, worker679d and exact progress match. No helper import, source, runtime, compiler, Cargo or target action occurred. Only this review is written.

## D1, successful capture would falsely report Source4 tests unchanged

`.claude/scratch/F-X387-Q1542-fixed-capture2-20261130/RUN.py:249`

The active BODY-QUALIFIED record still hardcodes source4_tests_unchanged=true. Source6 intentionally changes two Source4 expected-vector positions. The new checkpoint/manifest binding is correct, but it does not make that historical preservation assertion true. A successful run would emit a contradictory evidence claim precisely where the candidate reports its whole-test result.

Replace the stale claim with the exact Source6 test-correction identity and unchanged shipping/other-test scope, preserving the frozen Source4/5 history. Do not change the successful footer, setup, strict/G/payload predicates or expected values. This is capture evidence metadata, not a reason to rerun or alter source semantics inside capture.

## D2, active grant template pins the wrong helper and OLD body scope

`.claude/scratch/F-X387-Q1542-fixed-capture2-20261130/ROOT-GRANT-TEMPLATE.json:3`

`.claude/scratch/F-X387-Q1542-fixed-capture2-20261130/ROOT-GRANT-TEMPLATE.json:5`

The included template pins e7abff0b rather than actual helperd7c213b250ae57a7a3e03e387d720bbc238a49b31cf98d491dcbd39ed0ed6dcc and describes one OLD body. RUN.py166 requires the real helper digest and its active terminal decider requires FIXED exit0. Consequently the sealed proposal's grant template is inconsistent with the helper and requested phase. It would stop at helper_changed if completed by filling only its stated manifest placeholder and permission.

Correct the template to the actual successor helper identity and finite FIXED scope, retaining execution_permission=false and separate post-review Root authorization. Reseal after the D1 helper correction, using that final helper hash. Do not weaken the helper digest check or reuse an OLD101 decider.

## Source correction assessment

The complete actual source diff moves only the existing absent end-property vector to slot2 and existing content vector to slot3. Its inverse restores all Source5 bytes. Canonical `.claude/plans/F-X387-design.md:891` independently fixes opening, sdtPr, sdtEndPr, sdtContent. The unchanged lower `crates/rdocx-oxml/src/properties.rs:1585` classifier assigns the same slots. Values, namespace facts, presence and other assertions are unchanged. This is a contract-derived test correction, with no shipping, qualifier or learned-output normalization.

The earlier Source5 full-span progress and later order failure remain separately preserved, with old tail unvisited at that epoch. Neither this correction nor that failed whole body supplies full GREEN.

## Remaining capture assessment

Static comparison shows unchanged generic functions and the intended Source5-to-Source6 checkpoint rebinding in main. Active source authentication requires the actual14-member envelope, all7109 inputs, configuration30, both correct plans and exact progress. Tool/environment/own-manifest/copied-artifact guards remain. The actual fresh all-features library artifact, completed sole catalogue and same exact carrier are still required.

Five actual children remain the maximum. BODY must return0 with one passing-test footer, exactly one setup receipt and exactly one later strict/G/payload pass receipt, with no panic or OLD assertion. Actual exits and first unexpected/unvisited frontiers remain preserved. Those deciders require the later assertions and old tail to pass, rather than treating the repaired full span alone as complete qualification. No additional concrete source/capture defect, smell or nitpick is established.

Preserve both packets and complete normal capture-metadata correction plus different affected assessment before any grant. All broader Native/resource/HLD/microscope/LOCAL/final obligations remain due. Defects: 2. Smells: 0. Nitpicks: 0. END.
