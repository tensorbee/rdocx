# F-X358 Source24 contract pass 15

Review mode, changed revision 4.11 only. Disposition: 1 defect, 0 smells, 0 nitpicks. The proposal is not ready for adoption as written.

## Evidence and independence

The reviewed sole plan is `.claude/plans/F-X358-design.md`, 1851203 bytes, SHA-256 `9c861ff36eeeb0d3a02caa18866704850a4c8633ad0ff3819ba200f50343f4ac`. Revision 4.11 starts at line 10178. Its appended proposal matches the supplied routing handover, 23355 bytes, SHA-256 `d1e6f70531c7224739d046dba74c9c33bc67adcbdc8c88e26ac52cfc9c86b95c`. Both members of that packet's actual `members` manifest were authenticated. Manifest SHA-256 is `2f9224d110473c25c4e92515f977afb8f3490709778219ceb452901c438cd54d`.

Source citations below use the immutable `.claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT6/SOURCE/` tree, abbreviated `CP6/`. The five supplied source pins were checked against those images. In particular, lower `text.rs` is 3184986 bytes with SHA-256 `dcfe60318ef4dd14b7a2b67cc66851343d4ee835dbafb494aefcf58f15d0984f`, and `content_control.rs` is 230630 bytes with SHA-256 `087f805a31c73ed9cf574963ea33af3d21952d0b398f81f65dc10f11704e4af7`.

The revision author is a different agent. This pass does not independently reassess my earlier crop readiness or grant approval to the entire Source24 implementation.

## Defects

### D1. The namespace-copy operand is an unused future product hook in this bounded increment

At `.claude/plans/F-X358-design.md:10212`, the proposal adds a new optional transcript operand to both namespace-closing functions. It specifies new copy collection and failed-prefix accounting at line 10218, then mechanically migrates existing callers to `None` at line 10232. At line 10234 it explicitly states that the selected paragraph and recursive control routes parse captured raw directly, enables no `Some` for the existing body, table or placeholder closing paths, and justifies availability for a later ancestor selection. The closer-specific `Some` test at line 10296 does not establish a product consumer of this new operand.

The frozen executing code supports that distinction. `CP6/crates/rdocx-oxml/src/text.rs:30535` passes the captured `raw` and inherited `prefixes` directly into the existing SDT constructor. `CP6/crates/rdocx-oxml/src/content_control.rs:3725` does the same for recursive SDTs. Neither selected edge invokes the namespace closer. The actual closer at `CP6/crates/rdocx-oxml/src/text.rs:44443` and its root helper at line 44766 are therefore additional scope without a selected product `Some` caller in the proposed chain.

This creates optional machinery and caller churn solely to anticipate a later implementation lane. It conflicts with the repository's requirement to avoid parameters and constructs for hypothetical consumers. Calling the transcript concretely available does not close the missing consumer.

Recommendation: defer the two closer operands, their transcript collection, mechanical operand migrations and closer-specific new `Some` controls until a concrete body, table or placeholder ancestor lane actually needs the transcript and its complete transport can be reviewed together. Retain the selected direct paragraph and recursive-control factual routing, the substantive empty-row method, the numeric constructor mappings and the three Simple branches. Alternatively, supply the exact selected product `Some` caller and its current complete ancestor closure before requesting this extra scope. This deferral must not weaken canonical or inherited Word namespace positives, remove accepted wider ancestor `Some` duties, or convert bounded `None` migrations into provider completion credit.

## Other affected closure checked

No additional defect was established in these proposal obligations:

- The empty-run method preserves the old SDT manual empty model at `CP6/crates/rdocx-oxml/src/content_control.rs:3390`. It does not substitute the attribute-retaining constructor at `CP6/crates/rdocx-oxml/src/text.rs:16401`. Its proposed physical observation follows successful old capture, with actual zero synthetic slots and no invented typed properties or tokens. The existing text constructor is a genuine second caller.
- The eleven SDT entry callsites are accounted for. Selected paragraph and recursive-control edges receive the independent bag. Facade, body, table, placeholder and existing direct test edges remain explicit `None`. The reader-side inline reconstruction at `CP6/crates/rdocx-oxml/src/content_control.rs:3542` receives the bag while the writer-side call remains ordinary. The proposal preserves exhausted iterator checks at line 3643 and restores physical roots on both success and old error paths.
- The numeric input, temporary paragraph and final SDT indices are separated. Physical root restoration and successful logical-path commit have different frontiers. Actual source and parser predicates remain unchanged. The bounded wider-ancestor limit is explicit at `.claude/plans/F-X358-design.md:10271`.
- The three paired Simple branches retain their actual constructor and registration frontiers. `CP6/crates/rdocx-oxml/src/text.rs:18826` registers after the body succeeds. The existing ordered-result parser at line 19927 already accepts the independent bag, and its relocation at line 19979 removes the generated paragraph prefix. The proposal separately identifies full physical interior, leading `fldData`, selected cache bounds and final child indices. Empty Simple acquires no invented paired closing event. Successful rows commit after old registration and reached work survives a late error.

These are static contract checks, not executed fixture results or completed implementation credit. The remaining postorder, crop, fact-hold, strict predicate, full ancestor and public G1 obligations remain required.

## Smells

0.

## Nitpicks

0.

## Limits

No source, plan, progress, controller, target or runtime change was made. No Cargo command, compiler, test or diagnostic was run. This pass makes no provider completion, whole-source clean review or runtime success claim. END.
