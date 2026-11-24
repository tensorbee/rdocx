# F352 initial related lower-parent bridges, contract pass 1

Defects: **1**. Smells: **0**. Nitpicks: **0**.

## Scope and authentication

Independent assessment of q524's new bridge proposal. I authored adjacent Native factoring, forest and numeric/activation proposals, not this lower family contract. Those artifacts are comparison context, not independently recertified here. This is a bounded contract review, not compiler or implementation evidence.

Read HND first, full CONTRACT and direct PINS/MANIFEST. All three members and fifteen directly pinned ordinary inputs authenticate. CONTRACT is `4c2057747163993976d36fe0fd0c22c7be445c0a52a2a1babc65f1beb0ccfad4`. MANIFEST is `9dc9e3e041a50cf36544a66a285898aa5be174ed430b88dc12de6a6b2cb3b737`. No predecessor recursion. Source inspection used only the named admission, notes/comments reader/writer, Source family and paragraph core definitions. No unrelated optional definition or withdrawn scan was used. The report was absent and untracked before writing.

## D1. The chosen footnote writer factory has no declared cross-module access for the operation gateway

Citations: `.claude/scratch/F-X352-q504-initial-related-lower-parent-bridges-contract-20261122/CONTRACT.md:35`, `CONTRACT.md:93` and `CONTRACT.md:96`. Actual selected factory: `/private/tmp/s961-f352-model-acquisition-current1/crates/rdocx-oxml/src/footnotes.rs:208`. The operation's private identity field is in `.claude/scratch/F-X352-q504-glossary-storage-source-prep-20261122/prepared/crates/rdocx-oxml/src/document.rs:6167`.

The document-side operation gateway is specified to borrow its private identity context and call the whole existing `CT_Footnotes::to_xml_root` algorithm. That method is currently module-private `fn to_xml_root`. The concrete table changes its arguments to add a parent, but specifies no crate-visible access change. It therefore does not make that chosen factory callable from the operation's document-module implementation.

Calling the already crate-visible `write_xml_root_in` instead would not resolve this exact contract as written: the gateway must retain the complete existing Vec/Writer and W14 tail in one substantive factory, rather than copy that algorithm into document.rs or omit its tail. Moving the gateway into footnotes.rs would also require a real private identity/context-loan boundary that this proposal does not supply. This is a missing concrete callable, not a demand to implement or compile the design before review.

Specify the narrow actual crate-private visibility/signature for this factory. Likewise state the crate-visible declaration of the newly proposed comments `to_xml_with_parent` when called by the document-side gateway, rather than leave its access implicit in the word private. Neither needs a public factory or public context export. Preserve the single old factory bodies, full Result order and one successful-boundary guard. This report makes no code change and does not claim an executed visibility error.

## Otherwise supported bounded direction

The three proposed public operation methods at CONTRACT.md:13-17 are substantive coordinators, not a numeric grant or aliases of standalone factories. The raw notes path at CONTRACT.md:25-31 preserves the actual old admission then controls_for then one real parser. The authenticated lower document `admit_reader_source` performs capture planning/admission and classified admission. The proposal keeps those old checks while explicitly forbidding a nested positive accounting seed. It does not fabricate a Source or revive the removed resource_registry.

The reader substitutions retain actual family shapes and five-input combined paragraph output. Notes/comments part and child methods pass the same context. Their Source callers retain their real mapped cursor and origins independently of accounting. The actual document `source_notes` and `source_comments` bodies preserve check_source, old field-work refusal, map setup, part parse and publication/read-facts assignments. The contract identifies withholding and later actual finalizers as still requiring source proof. It does not relabel empty map, unrelated None or missing receipt as a resource refusal.

The writer plan preserves the relevant old differences. Notes creates Writer before its notes-reference collection and validation. Comments performs validate_writer before Writer construction. Both retain their W14 tail before the bridge's one otherwise-success guard. Existing errors escape before that guard. Private inherited factories do not finalize per paragraph, and the separate Native outer acceptance remains distinct. No reserve(0) observer or duplicate serialization is proposed.

The work/parent tuples at CONTRACT.md:71-104 follow the selected024767ce direction using two real operands. Actual paragraph write_xml_core_in has seven total inputs, and write_xml_content_mapped_in also has seven. Replacing the existing work parameter with its pair avoids an eighth parameter. Ordinary workNone routes retain per-paragraph local work creation at the actual reached private paragraph writer. Real supplied Source workSome remains supplied work and is not replaced with the operation's empty field_work. The parent's numeric context does not stand in for FieldXmlEmission, source bindings or maps.

The family caller map is finite and explicit. CONTRACT.md:61-65 and114-120 name standalone/Source part readers, their child parsers and Source writer families. The proposal acknowledges that this is not the entire shared paragraph-writer caller census or a completed borrow proof. Its Source work/identity field borrows, full writer tuple propagation and standalone root providers remain genuine source stops, not available helpers inferred from the table.

The Native mapping at CONTRACT.md:122-128 correctly leaves drawing closure, fragment owner scan/namespace closure and append work unfinished. Ordinary clones and raw parent bytes create no new input, and a template SourceNone fallback must still inherit its real writer.operation. CONTRACT.md:130 onward retains actual old error priority, short locks, nonescaping context, public API/HLD/SemVer selection, production identity/provider and real refusal controls. Those acknowledged gates are not additional findings.

## Disposition

Return D1 for a separate finite callable/visibility correction. No other defect, smell or nitpick is identified in this bounded direction. The report does not approve public API availability, standalone providers, full first emission, complete forest, Source/Original funding, production promotion or formal readiness.

Only this review file was written. No source/shared edits, Cargo, formatter, target, runtime, helper, script, controller, generator, process or held-tree work. The pass ends here without remediation.
