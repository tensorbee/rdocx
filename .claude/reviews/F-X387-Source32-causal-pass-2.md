# F-X387 Source32 source-causal pass 2

Independent read-only continuation, assessing the newly sealed author trace. Pass1 remains immutable. No source, fixture, oracle, plan, progress, scratch or runtime was changed. No proposed repair is approved by this report.

## Custody and scope

Authenticated all three members of `.claude/scratch/F-X387-Source32-enclosing-story-causal1-20261130/MANIFEST.json`, SHA-256 `9c2f338825c2a5cd5e8356a82926f6ae3a02807edcd9967cbb25c7a07c548ea6`. Read the complete notes, identity and handover. Notes SHA-256 is `506265385d1a0d4efb012b2d52d7e64dbcb80041fd0e1e3f277ec805ed584729`. Handover is `460ff42ab0ba0f9527e22b12cbe5c2b8acec78206152263311d85d77ba5b2297`.

Independently checked the cited source chains against current worker files and their pinned hashes: comparison `5e382b9bba06027d460619736ec43028bda35db8cf3e9b983e2f5fc8f1f2ae19`, progress `7d09eb97215ec8a24f78c7e39ebb4f8cb53b88f729e2ccc1062db4e5b8b1ed76`, lower text `9cd339f3badc44d62d4f1f673718b2a5e9bf724547d5b7426a01ddcc60b28674`, and lower properties `f9d9e1d356a45f24a37b3dfe7c54c5c85896c981fd18563e635ded0eb8cf73c3`. Reauthenticated all 20 Source32 members, all 100 actual execution members under manifest `eb84a7291d0d418ca64f6b102731858dd3aceb9db9ec458ee6ca304d91200cdc`, and the operative plan `d194faa317681ebffd91176c2cfb290d7c55025077d8dbe5b586984eede25022`.

Source citations below refer to the authenticated worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/`. Comparison line numbers also match the immutable Source32 `AFTER-comparison.rs`.

## Findings

Defects: **2**, comprising one product coverage gap and one private-test setup mismatch.

Smells: **0**.

Nitpicks: **0**.

### D1. Nested instruction openings cannot satisfy enclosing control coverage

`crates/rdocx/src/comparison.rs:15749` records a physical display-node opening only when `active` is true. That predicate considers only the last Field's cached phase at `:15716`. A complex child begin pushes a false phase at `:16227`, and only its separate marker makes the phase true at `:16266`.

The actual enclosing depth1 fixture puts a complex child, including a distinct instruction Run and instrText, inside the enclosing control's content at `crates/rdocx/src/comparison.rs:43710` and `:43720`. Both instruction openings occur while the child phase is false. They are absent from observed_nodes, even though their ancestor root remains in its result phase. Physical ordinals still advance at `:15737`, so a later result opening cannot legitimately supply their paths. This is the sole observed_nodes insertion site, and the resulting vector is assigned directly to display_nodes at `:16681`.

Those openings are nevertheless required by the actual enclosing residual partition. The lower producer establishes maximal partitions at `crates/rdocx-oxml/src/properties.rs:1523`. It recognizes content Runs at `:1364`, and Run instrText and fldChar are modeled at `crates/rdocx-oxml/src/text.rs:39401` and `:39414`. The selected control opening and content opening are pieces0/3 at `properties.rs:1573` and `:1584`, which do not activate metadata payload1/2 under `:1672`. The recursive emitter therefore retains these known instruction paths in modeled_nodes at `:1714` and traverses their children at `:1739`.

Aggregate qualification constructs its visited set only from display_nodes and requires every partition modeled path to be present at `crates/rdocx/src/comparison.rs:15468` and `:15484`. Consequently, if this actual enclosing aggregate reaches that tail, its missing instruction paths necessarily cause refusal. The mandatory positive cannot become qualified merely by repairing an earlier owner-index decline. This is a source-proven coverage mismatch, rather than evidence that the unchanged fixture should expect zero correspondence.

Actual Body14 confirms enclosing=true/depth1 has zero qualified sites and fails found1 at `crates/rdocx/src/comparison.rs:43810`. It does **not** prove that this coverage check is the earliest dynamic decline. Recursive owner rows lack invocation identity, some index Options are absent, and reached proof/payload comparisons are equal. Preserve those limits and the earlier passing preceding-sibling partner. No depth2 partner ran.

Required correction boundary: physical concordance must cover the real required nodes without granting semantic display, property or control permission merely from their presence. Preserve the real reader, Field admission, Source/constructor proof, namespaces, old Results and actual work accounting. Skipping required modeled paths or relaxing ancestor/tuple proof would not resolve this defect within the existing contract. The author's suggested mechanism still requires its own concrete design and assessment.

### D2. Healthy private policy baseline captures the wrong logical story

`crates/rdocx/src/comparison.rs:43237` sets the private capture's logical story to `document.doc_part_name`. Its actual package uses `word/document.xml` at `:43207`. Body15 captures both publication roles with this helper at `:43835`.

The occurrence copies that story at `:19707`, metadata origin retains it at `:19468`, the tracked result frame retains it at `:37605`, and publication origin retains it at `:37663`. The emitted ControlPayload address copies the retained owner's story at `:35612`. There is no logical-story normalization along this chain.

The healthy reconciliation inspects the same edited package through normalized_package at `:43869`. Main inspection supplies logical location `body` at `:10878`, and guard_source_body_at initializes its snapshots from that location at `:17251`. Index construction takes the occurrence story at `:9221` and inserts it into the physical-control key at `:9283`. Claim lookup instead requests the captured address story at `:9717`. The private claim's package-part string cannot equal the actual main inspection's logical story. Thus its exact index lookup necessarily misses, consistent with the actual8793/2 stop, regardless of whether a particular expected physical entry was otherwise produced.

This is a test setup defect, not evidence that production story matching should change. The production compare_body initialization already uses its actual operation location at `:22176`. Physical part identity is separately retained and cannot substitute for the logical story.

The healthy baseline must construct its capture with the real operation context before policy creation. Keep package bytes, roles, the actual policy pair, assertions and later negative partners. Do not rewrite emitted claims, remove story from the lookup or infer authority from equal bytes. No specific helper signature or eight-caller amendment has been assessed here. The current healthy failure leaves direct-owner, cell, role and conflicting-replacement tails unvisited, so their later outcomes remain unknown.

## Evidence limits and disposition

Actual Source32 remains eight END children, six exit0 and two ordinary libtest101 exits, with CHECK, fresh LIB and both catalogues passing. Both selected functions failed. Pass1's numeric observations remain correct, but this new source proof resolves two of its previously open causal avenues. It does not identify the earliest dynamic Body14 gate, prove an entire index empty, or establish every remaining prerequisite of either positive.

No original-coordinate mismatch is demonstrated by reached proof/payload comparisons. No ancestor waiver, rebasing, extra parsed Source, new grammar, quota increase or weakened oracle follows from these findings. Both fixes and their exact caller/work/error closure require separate authorization and independent assessment.

Source31's thirteen passing functions retain unchanged-semantic applicability without replay. Original Mixed's actual diagnostic/staging coverage does not supply missing acceptance, rejection or save/reopen evidence. Temporary observations and inherited Q1577 cleanup, HLD, full working, strict/FMT, source-resource/scoped/LOCAL and lifecycle/final gates remain due. This report supplies no runtime or repair approval.

END. Return control to Root.
