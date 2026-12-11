# F-X405, Source38 Native root declarations, applied pass 1

**Reviewed**: One existing Native source file, seven hunks adding170 lines and removing7. Three existing-module test functions are new.
**Verdict**: 2 defects, 0 smells, 0 nitpicks. Both findings concern test premises. No new production defect was found in this increment.

## Authentication and scope

Read HANDOVER first, complete owned diff and exact before/after images, inverse, test addition, work/caller record, current approved Q1826 direction3 and worker progress. Authenticated all25 Source38 packet members against manifest `7bac8c47c24aa2a73dc08ce1eace2b11f280d99109811f438e331b3e043dd5f5`, including HANDOVER `142b1a099d80e7e8ad1233e32eb0bbff391dc8c9c12fb8d8274598fc51c4e1ca`.

All7563 current tracked worker files and modes match the after inventory. Before and after differ only in Native document.rs, preserving all7562 other tracked files. Current355 source entries, all modes, configuration30 and HLD5 match. All354 other source entries, including complete lower/Layout production and earlier tests, remain exact. Independently replayed every unified context/removal/addition in both directions. The complete forward produces the afterimage and inverse restores the complete beforeimage. Current progress equals its sealed afterimage, preserves the complete ACK/before prefixes and acknowledges sole1741011-byte plan `a638ef16f05e7fb304f1482c24df245fa57821a121e184eebd16fa0f6776686f`. Actual worker remains work/f-x405-codex at f6f3153bf6aa2f0dd0b4dae4dc9783deb3086d5e.

In citations below N is `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x405-codex/crates/rdocx/src/document.rs`, D is that worker's `crates/rdocx-oxml/src/document.rs` and T is its `crates/rdocx-oxml/src/text.rs`. These are current ordinary source files.

## Defects

### D1, supposed healthy MODEL parents have zero admitted namespace input

`crates/rdocx/src/document.rs:84255`
`crates/rdocx/src/document.rs:84341`

The binding test parses only canonical xmlns:w plus an empty body, then acquires its positive parent from that model at N84256-84257. The setter test similarly acquires from canonical xmlns:w plus an ordinary typed text paragraph at N84341-84342. Both assume a successful declaration push, at N84265 and N84347 respectively. The partial-prefix partner reuses the same empty model at N84269 and expects the first r declaration to be installed before the oversized wp refusal at N84277.

These MODEL inputs contain no admitted held namespace/raw slots. The actual document parser skips canonical xmlns:w at D16440-16456, so the literal Word namespace URI does not become extra_namespaces. Attribute-free body starts produce no retained record because T1176-1184 returns None for empty attributes/declarations, as used at D16496 and D16536. D6269-6275 counts only actual extra namespace pairs, namespace root attributes, raw backgrounds and body children. D6195-6225 counts actual retained body/paragraph/run raw data and nested typed owners, not ordinary text or a conventional prefix string. The empty and plain-text fixtures supply zero such bytes. Actual acquisition therefore gives limit0 at D6474-6481. The first positive namespace request at D6690-6697 has strictly positive demand and must refuse under D6659-6675.

Consequently the purported healthy binding case cannot reach its lexical/finish assertions, the supposed partial-success prefix is absent, and the healthy setter cannot reach its package/model/install comparisons. This is a source-derived test-premise defect, not an executed RED or a product reason to grant capacity to canonical declarations or text. Use a genuine original host whose actually held namespace/raw input supports the required work, independently account its actual slots, and retain the zero-input fixtures as explicit refusal partners. Do not use generated output, scalar padding, a quota getter/setter or weakened assertions to fund the positive.

### D2, assembly positive acquires its parent from generated output

`crates/rdocx/src/document.rs:84311`

N84305-84307 first calls ordinary assemble_in to produce expected. N84311 parses that generated output, and N84312 acquires a new MODEL parent from the resulting model before the inherited assembly at N84313-84315. This admits the candidate-generated frame/declarations as new input capacity. The generated output includes the writer's wp and conditional w14 namespace context, so this is a material new input source, not merely an equality oracle.

The governing canonical Q1826 Native assembly contract requires the existing original-host parent through frame, child assembly and conditional declaration, with no generated-output acquisition. The general separate Body law also excludes serialization, parsed candidates and emitted buffers as new input. Exact output equality at N84316 cannot confer that authority. The test may pass after renewing capacity while failing to discriminate the prohibited implementation.

Acquire the parent from independently specified genuine original host/input before any candidate serialization, then compare the actual inherited output and geometry against the independent expected result. Preserve the real zero-input post-frame refusal partner and retained-root decline. Do not relabel the generated expected Vec as original input or infer eligibility from matching bytes.

## Smells

None.

## Nitpicks

None.

## Not found

The production _in core at N18098 retains the original guarantee/attribute/root validation before new status checks, actual BOM displacement, used-name selector, missing binding iteration, rank/physical insertion and old error paths. None retains the old format/into_bytes/splice algorithm. Some uses the actual checked BytesStart attribute region excluding its fixed synthetic tag name, with explicit &[u8] and one actual splice. A failed push cannot install its declaration, and earlier successful splices remain. Existing overflow mapping and lower Error conversion are retained. It neither acquires nor finishes a parent and creates no Source or capacity.

Successful no-insertion, Empty/EOF and final Some returns check actual status after the old reached prefix. The template-free assembly changes only its conditional w14 producer selection. The main setter preserves earlier shadow/scoped decisions and forwards the same parent through binding then w14 output before the unchanged source-block/read/install continuation. No duplicate planner, regenerated declaration after a dummy debit, extra parser, broadened namespace policy, new abstraction, module, public API or source file was found.

The new zero-input frame premise is consistent with the current actual frame path: fixed schema declarations are emitted by the unchanged root_start, no retained namespace record exists on the new empty model, and Frame returns before conditional w14. Runtime qualification of this control and the complete other test tails remains pending. No success is inferred here. The malformed old-error/no-install and sticky refusal assertions remain meaningful once their earlier prerequisites qualify.

## Qualification boundary

All three new tests are uncompiled and unrun. No compiler, artifact, exact catalogue, semantic PASS/RED, sensitivity, Native completion, full LOCAL/provider or final acceptance follows. Source37's actual three lower/Layout passes remain separate historical evidence with unchanged source closure. The three Native TOC field callers, Q1827 and all other declared F405 work remain explicit debt.

Only ordinary source and custody/review material was inspected. No Cargo, formatter, runtime, target, environment query, controller, process inspection, probe or held worktree was accessed. Only this review report was written. Review END and return to Root for separate remediation.
