# F-X395 generated property name contract, pass 1

Verdict: 2 defects, 0 smells and 0 nitpicks. The actual owner-declaration and positioned-replay handoffs are not yet closed. No production implementation is approved by this pass.

## Scope and inputs

Authenticated all3 ordinary members of active395 `F-X395-Q989-generated-name-contract1-20261125`, manifest `120d5e66713480f30dd3779c7333d731a38ec90a7425324e42f02f0eed5d38c2`. PROPOSAL.md is `0e2cadd7a04b62f5c562fa2180e3f723bb0c939831b978d38c78fc30b35c7db4`. Read its actual signatures, namespace operands, finite caller roster and open limits against the existing source.

The recorded actual RED remains runtime `7710ac899a46b425124c8d2d52b5643c268e0c64bbd773580726330983b16dca` on frozen eb952/source20. No runtime was reproduced in this review. The proposal correctly leaves code, HLD, tests and all10 mutations unchanged or held. Source citations below refer to the current active395 baseline, including the exact integrated707 property donor files.

## D1, some current property-owner declarations are unavailable to the proposed guard

Citations: active395 `.claude/scratch/F-X395-Q989-generated-name-contract1-20261125/PROPOSAL.md:13-17,23,30-32,51`, `crates/rdocx-oxml/src/numbering.rs:1444-1479`, `crates/rdocx-oxml/src/paragraph_properties.rs:185-225,309-451,1052-1055`, `crates/rdocx-oxml/src/text.rs:21961-21966`.

The proposal supplies the paragraph frame to PPr, then requires each nested property owner to overlay its retained local declarations. Existing ingress closure is not sufficient for every structured attribute container in that roster. parse_scoped_ppr computes the real property-root local bindings and passes them to the PPr reader, but CT_PPr has no retained root-declaration field. The framePr reader receives qualified prefix facts, then stores an unknown attribute as only its lexical name and value. It does not retain an inherited declaration from the PPr root on that typed frame owner.

A concrete source discriminator is a q Word paragraph with x bound to urn:outer and an admitted wrapper, containing a separately qualified Word PPr whose root locally binds x to urn:inner. A modeled framePr inside it carries x:flag="kept" without its own local x declaration. The parsed frame stores x:flag but loses that enclosing property-local binding. The proposed original-current operand derived from the paragraph frame then supplies urn:outer. Destination can also supply urn:outer, so the new attribute guard could report equality while the retained source attribute originally meant urn:inner. This is a source-supported unavailable handoff, not an executed new output.

The proposal's missing-context refusal does not resolve this case: an outer binding is available but is the wrong owner binding. Nor can the general assertion that raw carriers are namespace-closed establish the separate structured attribute carrier's scope. Closing raw subtrees and retaining child-local xmlns pairs is not equivalent to transporting the missing ancestor-local declaration.

Before product edits, close the actual declaration producer and storage/consumer path for each affected structured container, including this framePr case and the other roster members. Use actual retained reader facts or an explicitly reviewed ingress closure. Do not reconstruct a declaration from the generated destination, silently reinterpret the current attribute under its ancestor's different binding, or add a public model field without its compatibility decision. A conservative refusal needs a real discriminator for unavailable ownership, rather than treating a known outer URI as proof. Add the corresponding real local-property-shadow input and output meaning check to the finite verification contract.

## D2, raw replay lacks an exact original/destination context and root-scope lifetime

Citations: proposal `PROPOSAL.md:21-25,30-37,51`, `crates/rdocx-oxml/src/paragraph_properties.rs:1449-1464,1467-1477,2225-2280,2344`, `crates/rdocx-oxml/src/run_properties.rs:1637-1696,1700-1733,2678-2690,2705-2734,2829-2851`, `crates/rdocx-oxml/src/document.rs:12609-12669`.

The positioned paths first generate a complete modeled buffer. Any property-root emitted scope installed inside that modeled call has ended when it returns. Existing PPr and RPr raw replay then copy the generated root and interleave raw children without installing that root's namespace scope. An ambient emitted snapshot at the subsequent raw write therefore does not necessarily describe the actual generated property root and its local declarations.

This matters precisely for the proposal's supported fallback. If a generated property root introduces a fresh Word prefix, a raw name previously unbound under that prefix must be checked against the destination containing the new declaration. Checking only the still-active parent scope can incorrectly compare absence with absence. The contract must identify where the actual replayed root scope is installed and how long it survives every raw/attribute write, or pass an independently derived actual destination scope explicitly. The general instruction that roots register a scope does not give the existing positioned replay this missing lifetime.

The proposed concrete replay context is also deferred rather than specified. RPr's current seven-argument replay functions carry foreign-word, emission, mode and prefix operands but do not carry role or the proposed original-current namespace. Section raw-position and story-reference helpers likewise have no such namespace operand. Saying to consolidate existing operands and freeze exact signatures with candidate code does not supply the missing values, constructor lifetime or caller equations before implementation.

Close the private context's exact fields, borrowed lifetimes and real producer at each call, including plain versus positioned recursion and section/reference raw writes. Keep paragraph-mark mode and ordering independent. Name the exact raw bytes that are checked and emitted where current helpers transform closure, including without_publication_word_declaration at text.rs:31381 onward. A guard over one retained image cannot justify a later different emitted image. Preserve the intended complete-frame raw bytes and the separate unchanged legacy policy. No new generic replay framework or Source authority is needed, but these concrete handoffs must be selected before candidate edits.

## Supported direction and limits

The naming direction is otherwise grounded in existing mechanisms. EmittedBindingSnapshot owns the live Rc frame, genuine_bindings_for returns actual declarations, and generated_word_name_in_actual_frame can select an existing alias or a declared fresh name. Keeping the snapshot alive while its borrowed plan is used is necessary. Qualifying an actual retained-attribute start before modeled attributes avoids a synthetic-root surrogate. The proposal correctly states that these selectors can add declarations and does not assume local restoration is automatically safe.

It also correctly preserves XmlWriteRole, separate Source operands, no-frame legacy behavior, actual relation IDs, integrated707 paragraph-mark modes, raw ordering and complete-paragraph sentinel staging. Those constraints do not close D1 or D2. Header/footer typed HdrFtrRef stores only type and relationship ID at header_footer.rs:1328-1333, so its actual modeled fields and separately retained section raw references must remain distinct in the final caller equations.

Amend the unavailable owner-declaration and raw-replay contracts, then obtain an independent successor before product work. The current RED and earlier inherited-property/exporter results retain their exact existing scope. Repair/GREEN, new finite property/section contrasts, scoped gates, full microscope and every final union/Native/Word/schema/hash49/CI/SemVer obligation remain pending. This review wrote only its canonical report and ran no Cargo, process inquiry, network action or cleanup.

Smells: 0. Nitpicks: 0. End of this bounded contract pass.
