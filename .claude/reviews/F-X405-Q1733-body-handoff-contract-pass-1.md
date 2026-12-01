# F-X405 Q1733 private Body handoff contract pass 1

Independent changed-contract assessment. Defects0, smells0, nitpicks0.
No source, scratch candidate, progress, plan, HLD or runtime changes were made.
The reviewer did not author the F405 product or plan.

## Assessed identity and boundary

The sole plan is576656 bytes, SHA256
e02b77a385aa5691e951e525478519d0915099dc4f651379d00189634a516d0b.
Its first573513 bytes exactly equal committed c3a69e0efc319708ccf0e013309cfdfd374d50a95b25a3eff985604c8cb07def.
Only the Q1733 appendix at .claude/plans/F-X405-design.md:8390 is new.
The read-only current worker document.rs identity observed during review is
1600742 bytes, SHA2564a70961209ee3c6b1b02010fbe86861602c48a80e895b011c1d2c97eea1d77eb.
Worker source references below use the F405 worker's crates/rdocx-oxml/src.
This is contract assessment, not applied-source or execution qualification.

## Caller, account and order assessment

The actual Body writer at document.rs:15891 currently has self, writer, mode,
mark, old WordOperationWork and emitted parent. Its model admission precedes
record preparation, root preparation, scope installation, physical opening,
marking, content loop and closing at document.rs:15898. Q1733 adds exactly one
final separate optional capture and forwards it to root_start and the existing
BodyPublicationContext without replacing any operand or reordering those stages
(.claude/plans/F-X405-design.md:8394). The operative prepared-root interface
already accepts that final capture (.claude/plans/F-X405-design.md:1159).
The existing shared context explicitly carries that same borrowed account
(.claude/plans/F-X405-design.md:1201). No new context or public signature is needed.

The two actual Body call sites are standalone to_xml at document.rs:15885 and
the document content writer at document.rs:16415. The actual glossary already
uses write_contents_marked at glossary.rs:2083 and glossary.rs:2090. Thus the
latest two-call census correctly supersedes the historical third glossary
wrapper call without dropping its content consumer
(.claude/plans/F-X405-design.md:8396).

The actual private method is write_part_contents at document.rs:16386, with
five operands including self. Its three callers are source_model_document at
document.rs:7765, source_model_document_from_read at document.rs:7829 and the
ordinary whole/frame writer at document.rs:16355. The sixth optional operand
specified at .claude/plans/F-X405-design.md:8398 closes the real document-to-Body
seam while retaining old field/output work separately. The existing Scoped
exporter at document.rs:6935 borrows the actual operation identity. The approved
MODEL move/exporter lifetime and no-reseed rule remain operative
(.claude/plans/F-X405-design.md:828). An output lease, source map or emitted
snapshot is not substituted for that parent.

Contextual document serialization remains the already selected public
CT_Document::to_xml_with_body_work interface
(.claude/plans/F-X405-design.md:1611), using the substantive writer rather than
adding another Body call. Ordinary entry acquisition/finalization stays at its
previously approved old-prefix frontier. Scoped and contextual entries retain
their real parent. Q1733 explicitly prohibits treating None as Source authority,
a parent inference or sticky-failure bypass and forbids an added acquisition or
validation pass (.claude/plans/F-X405-design.md:8398).

## Preservation and pending qualification

Q1733 preserves the grouped descendant interfaces, public API inventory, actual
seventeen-file lower scope and original qualification requirements
(.claude/plans/F-X405-design.md:8392 and .claude/plans/F-X405-design.md:8400).
The exact five-file HLD impact list remains
.claude/plans/F-X405-design.md:232. The amendment adds no new public capability,
Source constructor, allowance, wrapper, module or file.

The current inspected source still passes no capture at the root/context seam
(document.rs:15903 and document.rs:15908). This is the explicitly prospective
handoff being reviewed, not evidence of its implementation. Actual default
lower/upper typechecks, full caller migration, original21 selectors/four
configurations, complete LOCAL, HLD and final provider qualification remain
pending as required by .claude/plans/F-X405-design.md:8400. No unperformed
runtime, semantic or completion credit is awarded.
