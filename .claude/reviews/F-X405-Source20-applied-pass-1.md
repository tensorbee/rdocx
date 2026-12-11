# F405 Source20 Q1777 applied review, pass 1

Result: **0 defects, 0 smells, 0 nitpicks** in the complete two-file affected delta. This is not full F405 acceptance.

## Binding and scope

Authenticated all 34 members of `.claude/scratch/F-X405-implementation-checkpoint20-20261201/MANIFEST.json`, SHA-256 `9caa313afa35617384e5fc1581f9c3a1097fe0007e104d7e05881c56cda0b54b`. HANDOVER matches `952116f3bb7f80832ab958a11bed254cb2bd00ba6179ca2414084cbc11a4db2c`. Current worker source matches all 355 pins and modes, all 30 configuration pins and five HLD pins. Both inverse replay images equal their before images. Progress matches `7c6cc2d0b0d51d3657039b9fa182d6773ad4b11b0fc89b1f52f44df43970e6f9`. Provenance pins authenticate, including the separate Source19 safe repair packet, Q1777 proposal and review, historical failed Source18 CHECK and current canonical plan.

The operative plan is 712936 bytes, SHA-256 `bc3cb528135a7ab1e1ea8bfc954b63f917e2c22347c99d3010e1b43222baf7d2`. The acknowledged Q1777 authoring contract is its exact 694284-byte d48c prefix. The newer C10b suffix is explicitly unimplemented and receives no qualification here. The worker's historical plan does not replace Root's operative contract.

I reviewed the complete actual diff, producer context, caller closure, both new controls and preservation. I reviewed the prospective Q1777 contract but authored neither it nor this Rust implementation. Source19 repairs are the preserved baseline, not newly assessed changes in this pass. All source citations below refer to the packet's immutable `after/` images. No compiler or runtime was executed.

## Applied API and producer assessment

At `crates/rdocx-oxml/src/document.rs:6636`, `try_push_preescaped_namespace_attribute` has the selected public doc-hidden signature. It derives declaration-name length plus preescaped-value length plus four with checked arithmetic, returns false on overflow before mutation or debit, invokes the existing private admission, then pushes exactly once. It accepts no numerical debit and exposes no quota, source or owner-construction capability. `admit_namespace` remains crate-private. The method does not clone, retain, finish or renew the parent, parse XML, escape the value or retain the argument borrows.

The two Native replacements are at `crates/rdocx/src/document.rs:6077` and line 6115. Some calls the actual push on the existing recipe attributes buffer or direct event element. None retains the old direct push, without new arithmetic or accounting. Both branches still escape exactly once before the selection. Ok(false) maps to the existing overflow Other error, while lower errors propagate through the existing conversion without error-string classification. Prior namespace conflicts and actual source-range selection still precede admission. Push success precedes the unchanged compose_sources/event-write path. The selected byte amount is the actual appended attribute syntax, not an output-length guess or allocator-capacity claim.

The original three production callers and four direct tests retain their operand policies. The ordinary with-spans facade supplies None. The selected relationship query forwards its actual optional parent and preserves its separately repaired Vec result handling. Flush forwards the parent and retains the owner-classification boolean. The original four direct tests still use None. New direct calls are contained in the new control. No caller gains Source authority from an attribute, equal bytes or generated metadata.

Actual earlier successful declarations remain charged if a later admission refuses. The lower state preserves the successful spent prefix and sticky refusal without appending the failed declaration. Existing recipe/copy observation and output ownership remain distinct from the namespace invoice. No new observer, fabricated capacity, refund, quota or source registration was introduced. Public API visibility and HLD/SemVer obligations remain those explicitly adopted for Q1777. No old public signature or struct-literal layout changes here.

## Controls and preservation

The new lower control begins at `crates/rdocx-oxml/src/document.rs:16986`. It obtains a real model parent, compares each actual pushed declaration to the old direct producer, and independently sums name, preescaped value and syntax lengths. Default and aliased names and escaped quote, ampersand, tab, LF and CR references are covered. Repeated real pushes reach the existing finite bound without a numerical setter. The control checks unchanged pending output and spent prefix on refusal, retained earlier output, sticky finalization and a fresh independent healthy parent.

The Native control begins at `crates/rdocx/src/document.rs:127342`. It first requires actual modeled owners and a missing declaration that changes output. Healthy direct Some agrees with None in bytes and retained-owner classification. Recipe controls use an actual model writer source, paired held Body, real composed source and repeat_source custody. The refused recipe path restores the retained original producer handle before the attempt and checks that the old take-before-write path publishes no completed replacement. Direct repeated replay exercises the actual Native producer, and conflicting declarations retain precedence under both clear and sticky parents. None remains independent afterward.

The borrowed-event versus equal-owned-buffer range check establishes pointer-range discrimination. It does not claim that the production defensive invalid-source-range error was dynamically reached. That error remains statically before the attribute push. Arithmetic overflow is likewise checked implementation closure, not a fabricated huge-slice test. All constructor, branch, bound and later assertion premises remain uncompiled and unrun, so these are source-backed controls without GREEN credit.

The actual diff preserves all old test bodies, names, ordering, literal and numeric sequences except the intended producer replacements. Source18's ordinary foreign-word control, the three actual Field controls, six status units, Source19 safe repairs, original upper material, Q1719 gates, comparison and properties remain exact. Other 353 source files and all HLD files remain unchanged. No unrelated work or C10b implementation was folded into Q1777.

## Disposition

Defects: **0**. Smells: **0**. Nitpicks: **0**.

The applied Q1777 boundary matches its adopted contract in this affected static review. Compilation and actual producer-control qualification require separate authorization. Historical Source18 compilation failure is not current semantic RED, and static syntax/inverse checks are not compilation evidence. C10b, remaining directed branches/profiles, full F405 provider scope, HLD, LOCAL, full working review and final gates remain pending. The review ends here without repairs or execution.
