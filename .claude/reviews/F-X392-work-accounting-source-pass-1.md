# F-X392 work accounting source, pass 1

Reviewed the applied Q1578 Source1 instrumentation in comparison.rs and revision.rs, against the adopted accounting direction and canonical fda contract. **Verdict: 2 defects, 0 smells, 0 nitpicks.** Different implementation author. My earlier direction assessment was prose-only and does not supply implementation approval. No source, helper, HLD or evidence change, compiler, formatter, probe, import or product execution occurred in this pass.

## Authentication and scope

Authenticated manifest37 `5737bd1c30e8a31d4cacab19ee51e3cec27df867582ace3714fefa1c35a90312` and all37 payload sizes/hashes. Complete applied comparison is `0811a6e0c84cb899c3deeeb88d8c4e42f73a68afbfe3d62482029d536a3b3fd4`, revision is `5a53a72d038e38646f575b7f20d8a24f806dfd14f42d29276d4c63b27144b129`. Both actual worker files equal the archived afterimages. The owned diffs, beforeimages, inverse, preservation receipt, hook census, new test and unrun request are included. Other353 source inputs, config30, Python8cc and formatted CLI195 retain the recorded unchanged scope. Source citations below refer to these frozen afterimages in `.claude/scratch/F-X392-Q1578-source1-20261130/`, which are exact applied worker bytes.

## Defects

### D1, namespace allocation and copy observations omit actual new declaration work and failed-prefix storage

`revision.after.rs:6430` allocates the namespace prefix, then performs a fallible value decode at6432. After success,6435 clones BOTH prefix and value into the namespace map while6436 retains the originals in declarations. The hook at6443 records only one tuple's length in metadata_copy_bytes. namespace_clone_bytes at6410 counts only inherited.clone, so it does not cover these two newly executing String clones. The later scope_live_string_capacity sampling in the parser at4262 observes retained scope storage on successful events, not the omitted cumulative copy operations.

If a namespace value decode fails, the already allocated prefix at6430 is absent from the observations. If a later declaration fails after earlier valid declarations in the same opening, the parser returns through element_scope's `?` before its post-event live-scope/string sampling. The transient map/declaration strings that were genuinely created before that error are consequently not fully represented by those live capacity observations either. The existing root bad-namespace control fails in the earlier root reader and does not discriminate this nested element_scope prefix.

This contradicts the adopted direction's actual namespace clone/copy and failed-prefix accounting at `.claude/scratch/F-X392-Q1578-work-direction1-20261130/DIRECTION.md:28`, `:40` and `:44`. It is an observation defect, not a changed product error or demonstrated allocation overrun. Count the executed new prefix/value ownership and map clones at their actual sites with explicit copied-byte versus retained-capacity units, including allocations before a later error. Add a source-fixed nested declaration/decode competitor and a successful declaration partner that distinguish these operations without changing parser policy or scanning output to invent work. Preserve the same old Result and existing scope cleanup.

### D2, mapped output capacity is recorded from its predecessor Vec

`comparison.after.rs:2073` and2075 assign discovery_mapped_len/capacity from `stories`, before the mapping begins. The actual mapped `Vec<(StoryKind, String)>` is produced only by collect at2101. These observations therefore measure the input `Vec<StoryPart>`, not the actual returned mapped allocation. discovery_stories_capacity already observes that input owner separately. No hook observes the output Vec's actual capacity after collect.

The current implementation might reuse allocation in a particular optimized collection path, but the source does not measure or establish that reuse. It must not label an input capacity as an actual output capacity on that assumption. The claimed real mapped collection unit in `HOOKS-AND-UNITS.md:5` and the direction's actual allocation/holding-point obligation require sampling the actual resulting collection. Bind the existing collect result and observe that result's len/capacity before returning, without adding a clone, reservation, new traversal of payloads or changing the release allocation policy. Preserve the per-mapping executing counter and early discovery errors.

## Other assessed paths

The existing optional F404/F406 holder remains the single window owner. The new numeric subsection is cfg(test), its lexical macro borrows only around observation statements, and old fields and the six-value take keep their meanings. F392WorkScope saves/restores nested phases and records guard outcomes at `revision.after.rs:458` through508. The late guard's original/edited scopes and candidate Some scope unwind across ordinary early returns and errors at `comparison.after.rs:5224` onward and4993. No missing observation grants Source authority or changes a product Result.

Actual lookup/copy, note owner/duplicate loops, normal-map entries, common/moved storage, part discovery before exclusion, full site inventory and old/additional ancestor walks are instrumented. The new-ID probe hook follows the actual matching-move short circuit at `comparison.after.rs:5156`, and the final probe is after the complete collector at5308. None does not enter a new candidate phase. The original37 legacy None operands are retained separately from the preexisting F392 None partner and new unit partner, as enumerated in PRESERVATION.json.

Generic parser attempts and actual buffer-position advances are recorded around the real read at `revision.after.rs:4037` onward. Error read buffers are observed before returning. Name, scalar, revision metadata, declaration, child and scope storage have real executing hooks, subject to D1. Reused admission remains separate from Native row2's XML/event/owner work at3192 onward. No quota, parser allowance, Source credit or fabricated BTreeMap capacity is introduced. HashSet capacity and independent component peaks are not claimed as exact total heap bytes.

The single new test at `comparison.after.rs:66972` retains exact empty/missing/disjoint prefixes, normal-kind distinctions, three/four/five ancestor cases, repeated1/2/4 multiplicity, None site-equivalence, separate admission, namespace growth, two note errors, decode errors and later malformed reference precedence. Counts derive from authored geometry. Tests and recorded success markers remain unrun. D1 needs a discriminating namespace-copy/failure-prefix addition, and D2 needs actual output storage observation, before the accounting implementation is clean.

## Smells

0.

## Nitpicks

0.

## Evidence and remaining gates

The packet records standalone format, inverse/diff and prose success, with the prior failed progress punctuation check preserved. These are authoring checks, not compiled type or semantic evidence. REQUEST proposes one fresh all-features lib-test artifact and six positive catalogue/body pairs. No actual new build or body exists. Earlier Native, Python40, CLI106 and seven sensitivities retain their functional epochs and are not new accounting evidence. No replay is demanded solely for passive cfg(test) hooks or formatting. Scope closure, affected strict checks, independent working closure, genuine LOCAL and all original final riders remain pending.

Review END. Return for normal remediation, with no fixes inside this pass.
