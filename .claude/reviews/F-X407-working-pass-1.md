# F-X407 working microscope pass 1

Verdict: 3 defects, 0 smells, 0 nitpicks. D2 and D3 are two unique actual strict-gate diagnostics, not additional semantic ownership failures.

## Scope and independence

Full working diff against claimed Base/HEAD `4d6d9eba52ef01de846cbcc797429a4b286a7ede`, branch `work/f-x407-codex`, in `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x407-codex`: 13 files, 3073 insertions and416 deletions. This includes three Rust carriers, Python test/selection policy, the current feature plan and five HLD files. I did not author F407 shipping code, its test bank, Q1646/Q1660/Q1665 changes or HLD adoption. Earlier narrow reviews remain bounded comparison evidence. I executed the affected Source3 Native7 run, which is disclosed executor participation, not a separate independent audit of my execution.

Read the generated and canonical microscope command, workflow, sole approved plan in full, progress, current HLD intent and existing source/evidence. Root and worker plans both hash `1b7be90011986966a20d9d6dfa22888cd5a775c71e7e102a2679a8243f148b4d`. Authenticated Source3 and Source4 metadata packet members. All355 source and30 configuration entries match Source3. Of7463 tracked-input pins, exactly the approved plan/five HLD files differ after Source4 adoption, and all six match Source4 AFTER.json. This is an explicit metadata epoch, not a false whole-roster Source3 identity claim.

Current product pins are comments `7c20d3f1d6051008185cd39099c2c8c7ffc87bb3da6b6dd58771960561d7ce73`, document `96f53319948e733a396f6763cf51a5c046db458e9b2127030d353cecb3c5f11b` and template `39a186ebaca16ba549a3138df72a4978d92564bb8ae098a04cad6af5f99bb3ce`. Source citations below refer to that worker, not the older Root source. No source, progress, scratch, status or runtime was changed. Only this report was written.

## Defects

### D1, failed current-entry attribute work is not completely observed

`crates/rdocx/src/comments.rs:3844`, `:3850`, `:3853`, `:3861` and `:3910`.

comment_part_entries allocates an owned qualified attribute key before fallible decoded_and_normalized_value. The copied-string observation follows successful decoding, so a decoder error drops that already allocated key without recording its copy. Earlier successful attributes also reside in the current local BTreeMap. An attribute iteration/decode error or the later read_to_end error can drop that current map before entries.push, but the epilogue measures only completed entry-vector capacity and the reader buffer. It records neither the current attribute map's logical entries nor its owned storage prefix. Even completed entry attribute maps are absent from that epilogue's map-entry observation.

This contradicts the explicit reached failed-attempt and copied-string/storage contract at `.claude/plans/F-X407-design.md:138` and the current failed-prefix HLD intent at `docs/hld/12-testing-strategy.md:5355`. The existing work test proves nonzero aggregate fields and the final logical orphan failure, which occurs after successful parsing. It does not discriminate this earlier parser prefix. See `crates/rdocx/src/document.rs:62931` and `:62998`.

Record the real key allocation before value decoding, record owned decoded values only after their actual successful acquisition, and retain truthful current/completed attribute-map logical/storage observations across all old Results. Do not invent a BTreeMap capacity or exact third-party allocator overhead. Add direct qualified-parser partners with one or more successfully owned attributes followed by a genuine decoder or body-read error, plus an inactive-window partner. Preserve the original error and operation order. This is incomplete observation under the approved invariant, not evidence of a quota or functional publication bug. Root reserved Q1676 for this finding.

### D2, selected durable-identity guard fails strict lint

`crates/rdocx/src/comments.rs:4929`.

Actual scoped Clippy with -D warnings reports collapsible_if for the nested claims-length condition at4932. The code is a new F407 production hunk and blocks the mandatory strict gate. Collapse the same short-circuit predicates without changing evaluation order, map access, error or lifetime, rather than suppressing the lint. Actual diagnostic: `.claude/scratch/F-X407-scoped-gates-preparation1-20261130/EXECUTION1/STRICT.stderr:19`. Root reserved Q1677.

### D3, physical-inventory return type fails strict lint

`crates/rdocx/src/comments.rs:5407`.

The same actual scoped run reports type_complexity on the new `(BTreeMap<i32,[usize;3]>, HashSet<String>)` Result. Give the concrete existing physical-count result a suitable private representation or transparent alias while retaining its values, ownership, work and callers. No public abstraction or lint suppression is justified. Actual diagnostic: `.claude/scratch/F-X407-scoped-gates-preparation1-20261130/EXECUTION1/STRICT.stderr:45`. Root reserved Q1678. The lib and lib-test failure summaries repeat these same two primaries, not four unique findings.

## Smells and nitpicks

Smells: 0. Nitpicks: 0.

## Functional, contract and OOXML assessment

The two actual finalizers at `crates/rdocx/src/template.rs:3282` and :6309 share document.rs33733. Old preparation/reopen completes first, proof runs on that returned candidate, and evaluation drop/commit follow success. The no-change return remains earlier. No global save validator, intermediate copied-definition guard, garbage collection, synthetic marker or graph rewrite is introduced. Earlier mandatory Results remain before the new proof. Callback side effects already reached remain distinct from receiver atomicity.

The private original clone/flush occurs only after candidate preparation at comments.rs5137. Physical main and actual glossary ownership stay separate. Counts deduplicate normalized related targets, defined decreases choose original-order seeds, and original/final edges provide ancestry/retained-descendant closure. Shared marked sources and shared comment dependencies cannot lend ownership. Final selected roots need valid nonzero marker vectors, replies retain parentage, and copied IDs do not anchor an old root. Inspected closure, retained-definition and marker checks at comments.rs5200, :5245 and :5320. No additional functional defect found in those paths.

The shared graph reader's existing None roles preserve marker-first, definition, typed parse, companion and cycle ordering. Some selects logical definitions and suppresses only its internal marker inventory, while Some(empty) is distinct. Declaring root/context and selected raw spans feed the existing typed parser. Selected paragraph/terminal/parent/durable keys are checked against physical claims before unrelated logical rows are skipped. Reviewed ordinary parser errors, alias collisions, unselected unknown linkage, selected nonterminal misuse, cycles, main/glossary equal IDs and physical shared-target refusal. See comments.rs4512, :4691, :4878, :4994 and :5044. Actual F381 shared-reader hunk reconciliation and composed qualification remain due, rather than being inferred from this worker's implementation.

Reviewed source indexing, ranges, checked count/depth/projection arithmetic and invariants behind expect/index access. No new panic/overflow defect identified. XML remains a read-only qualified proof, with retained raw root/definitions and no serializer policy change. No new file/module/trait/generic/public API or second TLS was introduced. The existing staging owner keeps its old six-value protocol and private subsection, with checked observation accumulation and explicit retained-extents versus allocator/RSS limits. D1 prevents claiming that subsection complete.

## Tests, consumers and evidence

Reviewed the original28 bank and additive common-reader, partial-marker and work controls, not only their pass counts. Public destructive zero/one/two-copy legacy/versioned/formatter paths assert exact final refusal, reached import maps/callback prefixes and receiver/held custody. The separately authored conditional proves genuine111-to001 success, complete retained graph and save/reopen. Source/Bytes traverse the actual helper and final boundary. Scope controls distinguish unrelated legacy components, main/glossary IDs, physical aliases and selected parent/durable collisions. Existing no-change/version/callback/reopen tests distinguish zero proof work from an affected graph failure. These establish meaningful functional discriminators but do not cover D1's parser prefix.

Q1660 keeps exact destructive F378 T/S inputs and real import/source/note/callback prefixes while replacing impossible committed-output assertions with final refusal and original custody. General/rich positives remain. Q1665 retains the original selected Header/style/numbering fixture and uses absent-host source-derived identity plus abstract0/instance1, with definitions and Header references checked after save/reopen. Its actual affected Source3 Native7 completes all32 labels, including G-F-N and all destructive T/S rows. See `.claude/scratch/F-X407-Q1665-affected-native-preparation2-20261130/EXECUTION-HANDOVER.md:3` and the corresponding actual child receipts.

Source2 core8 actually passes, with original28 interpreted as24 explicit END rows plus four completed work rows. Source3 has exact shipping/original-bank applicability, not a relabeled old binary. Installed8 uses durable Rust-exported package hashes, fresh wheel/runtime/RECORD/import identity and eight actual collected/JUnit bodies. Q1646 registers s961_same_input and excludes it from ordinary fixtureless CI while preserving explicit mandatory LOCAL/final selection and F295's negative policy test. No skip or generated substitute input appears. See `.claude/scratch/F-X407-fixed-native-preparation2-20261130/EXECUTION-HANDOVER.md:1` and `.claude/scratch/F-X407-installed-python-preparation2-20261130/EXECUTION-HANDOVER.md:1`.

Consumed the separate ended sensitivity assessment: K1/K2/K4 have actual automatic semantic failures, K3 meets its original material criterion by independent manual assessment while automatic false and outer1 stay preserved. All variants restore exact source and final healthy8 passes. This is functional sensitivity evidence, not evidence for failed-prefix accounting. See `.claude/reviews/F-X407-sensitivity-evidence-pass-1.md:3` and :31.

The five current HLD hunks describe the actual transaction, physical/logical split, Some/None, public ValueError/atomicity, work units and pending qualification. They preserve neighboring intent and make no completion claim. A1-A10 and the original final obligations remain represented. No acceptance reduction or output-learned oracle identified.

## Gates and handback

Actual whole FMT is0 with qualified before/after guards. Root reports strict101 and two unique diagnostics above, confirmed in raw stderr. Later affected policy tests are not claimed executed here. Scoped capture sealing, source remediation and independent affected reassessment remain orchestration work after this audit END. The full microscope exit condition is not met.

Retain actual F381 shared-reader composition, prepare/integrate, final full Native/comment/template and installed typing/WASM/package union, Word/schema, immutable49/seven samples, Source/resource/RSS/timing, authorized CI, SemVer/F286 and sprint verification/review riders. No product or final gate was run by this reviewer, and no provider completion or release credit follows.

END.
