# F-X362 Q443 source-factoring contract pass 2

Defects: 1. Smells: 0. Nitpicks: 0.

## Scope and independence

Independent finite assessment of Ruby's Q494 paragraph/root-merge/QName proposal. I did not author this proposal or Numbering's pass1 review. I authored adjacent F362 continuity/design work and Q463 supporting design, and assessed other finite source/runtime packets. Those are comparison inputs only. This pass does not reassess the already clean factors, full terminal, property boundary or final Body policy.

Read the complete independent pass1 report, original ab76 HND, then new HND/CONTRACT/PINS and actual relevant b50 source. All six input pins and two output pins match. CONTRACT SHA-256 is da3073fc01d9230cd8cf3e1820396414aea0c217154855743a34f1a4bfc0d0ba. PINS authenticates8acb230276ec78da0c406a5a182f6a4f5b079111d0aa5f3d53f70edb62c43be6. Current sole F362 SHA-256 is193f2166b9f345d85351fdbda745e8a209c2e388124e8cb841bd15db8a0a92a4. The fresh report path was absent and untracked.

## D1. Three concrete signatures exceed the repository strict argument limit

Locations: .claude/scratch/F-X362-q494-paragraph-plan-contract-20261121/CONTRACT.md:12, :38 and :46.

prepare_xml_start_at has eight inputs including its receiver. push_root_attribute_record_at and merge_root_attributes_at each have eight ordinary inputs. These exact proposed declarations therefore introduce the known too_many_arguments violation under the repository seven-argument threshold. The mandatory scoped/full lint gate runs Clippy with -D warnings, as specified at .claude/commands/verify.md:103 through :106. The actual retained strict diagnostic at .claude/scratch/F-X358-q455-observation-run-20261121/CLIPPY-UNIQUE.json reports this same lint as8/7, rather than an assumed threshold or speculative runtime issue.

The proposal supplies no bounded grouping or selected exception, and its CONTRACT.md:5 expressly excludes a context wrapper. It cannot be carried verbatim into a source candidate that meets the stated strict gate. This is a prospective contract defect, not an observed compile failure of nonexistent source.

Recommendation: revise the exact argument shapes before source selection, using a coherent existing operand grouping or an explicitly selected narrow private grouping for the actual destination snapshot, resolved omission guarantees and inherited late-w14 context. Keep those distinct meanings and all existing role/source/emission axes intact. Preserve synchronous borrows, lazy guarantee queries, old parser/merge evaluation and scope/drop order. Do not merge guarantee bits with omission policy, infer fallback from para_id, introduce forwarding wrappers or add suppression merely to pass the gate. Reassess the resulting concrete signatures independently. No new public API or generic framework is required by this finding.

## Other finite assessment

The new paragraph boundary supplies the substantive information missing in pass1: actual start ownership tied only to emission, owned prefix/local declarations, and an empty structural branch distinct from eligibility. The static start buffer and copied attributes do not return borrows into self, para_id, a resolver or temporary declarations. Delaying child-context allocation/planning until the old continuation preserves its earlier error ordering. The actual original writer has admission before start creation, root-record processing before paraId and qualification, and child scope before start/content writes. See CONTRACT.md:9 through :31 and pinned b50 text.rs:22469 through :22523.

The proposal correctly separates merger omission guarantees from frame omission policy. Its explicit w14 query resolves an effective binding first, so a present foreign binding defeats the inherited late fallback. The lazy predicate preserves the old point of allocating bindings. Record and Plan inputs still share one substantive merger. QName qualification retains Source context versus Publication destination and local overlays, while empty Publication retains its separate restoration policy. See CONTRACT.md:55 through :78 and pinned b50 text.rs:416, :487, :521, :679, :737, :1228 and :1270. No separate semantic contradiction was identified in those specified choices.

Ordinary adapters capture existing ambient state without new fallible preparation, while the terminal supplies genuine uninstalled context and never installs prospective declarations or invokes a content writer. Real storage and any future recoverable metadata policy remain explicit source-selection boundaries. The actual source/borrow/type and earned behavior controls are not claimed performed. See CONTRACT.md:80 through :106. I do not infer additional type-complexity or lint failures without an established concrete result.

## Disposition

Defects: 1. Smells: 0. Nitpicks: 0. Return the finite signature issue for normal contract remediation before a source lease. The substantive paragraph/context design is not rejected by a hypothetical missing implementation. Other clean factors and the full terminal/property/Body/storage contracts are not newly approved. Only this report was written. No source, scratch, shared, live, target, Rust, formatter, controller, process probe or held-tree action occurred. No SourceReady, funding, hard202, Native, provider/formal or final credit. End of pass.
