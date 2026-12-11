# F-X352 Q543 glossary companion, pass 1

Independent minimal source assessment. Defects: 0. Smells: 0. Nitpicks: 1.

## Scope and provenance

Root authored this one-line companion. I authored adjacent F394 private source and reviewed the separate Q539 five-module cfg(test) acquisition source, not this glossary correction. This pass evaluates the actual supplied whole-image delta and Body/glossary ownership, not compilation or production namespace accounting.

Read HND first, whole before/prepared Rust images, full CHANGE.diff and PINS/MANIFEST. All five permitted payloads authenticate under manifestdc7253db635cb0807ce7df532165f8d463be3799542e71e215a6350fbd64cd36. Before is118,264bytes/75e1627df37b7e8a5d7adc490b67be154d4ebec9b57c5c1363713761683dee88. Prepared is118,311bytes/9f58e5423f62c1b7b8d94bfe2043b454b14540da4c98485606e3a9b64ce500bd. Removing the exact47-byte added line recovers the whole before image. The supplied full unified diff equals an independently derived diff.

The Body input was read through the existing frozen prepared Q539 document.rs, matching the exact pinned d98fed5264ac6cbddec2acd952b4fd6da16e62bb72d931db1a8bb019427d6967. No private/live tree, Rust, script, controller, runner or process evidence was needed or consumed. The reported first check101/E0063 remains its failed epoch, not a newly reviewed runtime. Later checks and actual120 remain unrun for this companion.

## Source assessment

`.claude/scratch/F-X352-q543-glossary-baseline-companion-20261122/prepared.rs:2020` adds root_attributes:None to the real empty docPartBody CT_Body literal. Frozen `.claude/scratch/F-X352-q539-model-acquisition-cfgtest-source-prep-20261122/prepared/crates/rdocx-oxml/src/document.rs:13654` documents this record as belonging to the actual main-document Body, with body-like wrappers/root-unavailable reads using None. Its actual nonempty reader explicitly returns root_attributes:None at14221. The added value is therefore the correct empty-wrapper state and completes the now-required exhaustive literal without fabricating a main-Body attribute record.

Glossary prepared.rs:2038 retains the real source wrapper's raw_root_binding_scope. Lines2066 through2069 retain the existing expanded_root_wrapper(source) and splice the serialized body content between that original wrapper. None therefore leaves wrapper namespace authority in the actual original source. It does not transfer, canonicalize or admit a new main-document root. The nonempty parser, serializer, old tests and all unrelated glossary bytes are exact. The separate five cfg(test) files are not changed by this companion delta.

No source defect or smell was found. The handover has one inaccurate causal description.

## Finding

### N1: Nonempty parser's final argument is controls, not Body metadata

`.claude/scratch/F-X352-q543-glossary-baseline-companion-20261122/HND.md:3` says the nonempty parser supplies root_attributes None through its final argument. Actual before.rs:2005 through2010 passes final None to CT_Body::from_xml_with_prefixes_and_owner_bindings_until. The frozen Body signature at document.rs:13972 names that operand control_facts. The actual root_attributes None is established separately in the returned CT_Body at document.rs:14220 through14224.

Correct that explanation to cite the explicit returned-body initialization. Keep the one-line glossary correction and all existing parser arguments unchanged. This is a factual handover nit, not a source-code defect or request for broader migration.

## Disposition

Defects: 0. Smells: 0. Nitpicks: 1. The code correction is grounded, with N1 to remediate in a separate normal phase. No actual successful check, lower-LIB build, saved120, discovery, body pass, production provider, formal or full-feature acceptance follows. Only this report was written. No source or shared record was changed. No live tree, target, Rust invocation or held worktree was used. Review ends here.
