# F352 Q504 Field-sink priority choice contract review

Defects: 0. Smells: 0. Nitpicks: 0.

This is an independent assessment of q524's new sink-choice proposal. I authored the predecessor publication-boundaries contract and adjacent witness design, not this choice. Those earlier artifacts are comparison inputs, not independently recertified here. No source or runtime assessment is implied.

## Authentication

Authenticated all four manifest members, twelve pinned inputs and three pinned outputs against their actual bytes and hashes. The manifest is `d5461d294ebc95836392c0a484b580322760ceadaabe993fb643369a4ec6a307`. The complete 14,479-byte CONTRACT is `d38ce0795120a316005d97ad6b629380203b7d3ec56038045bb1f0d62f5f3d41`. The recommendation is expressly unselected and source remains stopped at `.claude/scratch/F-X352-q504-field-sink-priority-choice-20261122/CONTRACT.md:73` and `:77`.

## Bounded assessment

The stated conflict is real at the source level. Paragraph, table and control adapters check actual Field-source failure after producing their local Result or Option and before interpreting their existing fallback at `.claude/scratch/F-X352-q504-admission-continuity-inventory-20261121/references/crates/rdocx-oxml/src/placeholder.rs:3019`, `:3080` and `:3133`. The checker reads the Field sink before the work refusal predicate at the same file's `:3271`. That sink stores a first message and reconstructs an error at `.claude/scratch/F-X352-q504-causal-index-source-prep-20261121/prepared/crates/rdocx-oxml/src/text.rs:2690` and `:2701`, and contributes to the old work predicate at `:4299`. Keeping statement order while inserting a new failure into that sink would change which old fallback is reached. The proposal correctly distinguishes this from an old parser error actually escaping its consumer.

Recommended B coherently preserves those old inputs and priorities. It excludes both new Body budget refusal and Body poison from the old sink at reservation, acceptance and retry, while retaining the new component's own sticky owner, selected-output checks, publication predicates and accepting finalizers. It preserves reached old errors and rejects otherwise successful acceptance through the new owner. These are explicit obligations at `.claude/scratch/F-X352-q504-field-sink-priority-choice-20261122/CONTRACT.md:31`, `:33`, `:35` and `:37`, not an unimplemented claim that the old Field checker already reports this new unit.

Removing the proposed accounting-only `WordParseContext.resource_registry` reference follows from eliminating its sole new use. Existing cursor and WordFieldInput registries, old admission conversions and old failure producers remain required at `.claude/scratch/F-X352-q504-field-sink-priority-choice-20261122/CONTRACT.md:39`. The proposal neither introduces a hidden message cache nor clears legacy sticky state. Its rejection of delayed promotion accounts for reuse of the same operation, rather than assuming final failure makes later calls impossible, at `:55` and `:57`.

The remaining work is honestly bounded. Old parsing or cleanup may continue after new refusal, while another selected Body output, including zero insertion, must check the same owner before allocation. No rollback of earlier publications or zero-allocation guarantee is introduced at `.claude/scratch/F-X352-q504-field-sink-priority-choice-20261122/CONTRACT.md:41` and `:67`. Complete accepting-root coverage, persistent context continuity, real capacity/root producers and genuine refusal, retry and poison fixtures remain source and qualification obligations at `:43`, `:81` and `:83`.

The recommendation is suitable for Root's finite policy selection. It does not establish complete root coverage, available APIs, numeric funding, Source readiness or implementation approval. No code, compiler or body execution occurred in this review.
