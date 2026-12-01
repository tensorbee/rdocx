# F-X405 Source9 reader incremental pass 1

Independent affected implementation review. Outcome: **2 defects, 0 smells, 0 nitpicks**. No fixes were made. This is not the full working microscope or a completion assessment.

## Source and evidence binding

Authenticated all 57 members of `.claude/scratch/F-X405-implementation-checkpoint9-20261201/MANIFEST.json`, SHA-256 `b69e6b7ca63d6b2312319f27d076adcd521239c1a9281d7d8d2c99a90824b568`. Reviewed the complete 183976-byte `OWNED.diff`, SHA-256 `b7c797e95332756cb6ddc83b28b37c8c9614b2bf2e2ad78696682fc99b4448df`, and affected before/after contexts and caller/preservation material. The scope is the twelve changed existing lower files: comments, content_control, document, drawing, footnotes, glossary, header_footer, placeholder, revision, ruby, table and text.

The governing Root plan is SHA-256 `89645b8dbd9bcd6ae9156b622e23c5221abcf2a26e3300f8cc42daa56e02abf1`. At the closing read, all 355 source-map entries, 30 configuration entries and five HLD entries matched the packet in the F405 worker. Progress matched `617a5406b2b1abfdf9413b73408167921df984306c537540f6a0c233ae697430`. The source map is `602d9580d5a4dcb2274da8f60e7878f4ef7046a6b667e702c2559085fd221b3a`. The unchanged upper thirty-row material was authored by this reviewer and is excluded from independent assessment. Its preservation remains covered by the packet and prior independent reviews.

Authenticated all 16 execution members of the separate Root-owned CHECK capsule, `.claude/scratch/F-X405-reader-CHECK-native-preparation2-20261201/EXECUTION-MANIFEST.json`, SHA-256 `ac01dfa7ea6ff9cb8779f6ff057bf8bf6f5cd509ba270afc01bd7bd8593f23b4`. Owned session 81109 actually waited for the outer exit 1. The compiler returned 101, all children ended and the lane was released. No semantic body ran.

Citations below use Source9 worker-relative paths and line numbers. The immutable matching images are under the checkpoint packet's `after/` directory.

## Defects

### D1. Reader context migration is not closed over its actual callers

The changed library does not compile. `crates/rdocx-oxml/src/text.rs:10947` supplies `(cursor, None, capture)` to a signature whose final operands are `(cursor, capture, ordinary)` at `text.rs:10955`. The same swapped observation operands occur at `text.rs:12277` and `content_control.rs:3218`. The paragraph fragment calls `confirm_standalone_paragraph` on the new WordParseContext at `text.rs:22299`, although that method belongs to its optional cursor.

The remaining compiler-confirmed closure errors are the omitted capture binding used at `text.rs:15414`, raw-cursor versus WordParseContext callers at `document.rs:8983`, `table.rs:3578` and `table.rs:4597`, and reuse of the cursor after moving it into the context at `placeholder.rs:3038`. Five existing test callers also still supply raw cursors at `text.rs:34206`, `text.rs:34327`, `text.rs:35292`, `text.rs:39242` and `text.rs:39266`.

These are one incomplete signature/ownership migration, rather than fourteen independent product defects. The actual CHECK reports nine library errors and fourteen library-test errors, including the same nine production errors. Close the complete caller set while preserving independent legacy None behavior, optional cursor semantics, mandatory inherited account custody and existing Result order. A syntax-only parse did not qualify this closure.

### D2. Cell, row and table SDT closure omit an already supplied numeric parent

`crates/rdocx-oxml/src/table.rs:3691` extracts the active capture from WordParseContext. Nevertheless, the actual SDT namespace-closure calls pass literal None as their capture operand at `table.rs:3814`, `table.rs:4252` and `table.rs:4820`. These branches subsequently forward the same context into the SDT parser. The omission is independent of cursor or source-map availability.

The selected raw closure performs its namespace debit only when that operand is Some, immediately before output allocation at `crates/rdocx-oxml/src/text.rs:32394`. Therefore an SDT captured inside an actively accounted cell, row or table can insert inherited declarations without charging that operation's namespace account or observing its sticky refusal at this producer. Later parsing cannot retroactively reserve this already incurred insertion. This contradicts the active-parent raw transport requirement in `.claude/plans/F-X405-design.md:1079` and the explicit independence of original context and numeric capture at line 1294.

Forward the actual held parent at these three existing producers, preserving their old discovery/arithmetic/reservation ordering. This finding concerns the newly migrated reader block, not the explicitly deferred Table layout/publication work. It is source-proven and has no claimed runtime discriminator yet.

## Remaining scope and limits

The review considered initial admitted-state seeding, inherited versus independent account ownership, private optional-cursor/mandatory-account context, public reader facades, Field/revision/ruby/drawing wrapper propagation, part roots, scoped/template/literal paths, namespace preallocation ordering, terminal checks and optional old-error catches. No additional defect was established in this bounded delta. In particular, this pass grants no Source authority from numeric accounting or map absence.

The preserved test-name/literal census is static evidence, not execution. Source8 foundation passes remain historical and do not qualify Source9. Source9 has failed compilation and has no semantic RED or GREEN credit. Remaining Field setters/writeback, Native publication and lifecycle closure, layout/Table/HTML/Markdown work, complete measurement, HLD, LOCAL, full working and scoped/final gates remain unfinished as disclosed in the handover. They were not converted into artificial incremental findings.

Smells: **0**. Nitpicks: **0**.
