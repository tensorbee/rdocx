# F-X358 Q370 concrete callables contract review, pass 2

## Counts and disposition

Defects: 0. Smells: 0. Nitpicks: 0.

Revision2 addresses Q383/D1 and Q384/D2 at the private draft-contract level. The revised transport and strict whole-line/clone contracts are coherent against the inspected core. No source lease, public API, implementation, compiler/runtime result or Q370/B1-B4 closure is granted. Actual source factoring, preservation and controls remain required.

Reviewed the complete ruby_cow_review-authored `.claude/scratch/F-X358-ordinary-native-closure-20261120/Q370-CONCRETE-CALLABLE-SUPPLEMENT-v2.md`, SHA256 `157b6d5d448ed8ce3320c795a899117ad87025c54ab594d246fc93d3345fe31d`. All8 associated pins authenticate, including unchanged v1/report and the four frozen sources. The full directional v1-to-v2 diff reconstructs revision2 exactly. My earlier design investigations are excluded from independent reapproval. Frozen source references below resolve under `.claude/scratch/F-X358-ordinary-metadata-q379-q380-20261120/prepared/`.

## Q383 result ownership and commit

ParsedRubyLine now owns the actual run vector and an optional paired full-facts/projection record. Its explicit return crosses the boundary that v1 omitted. Both actual rt/base assignments are specified, including replacement of the previous fact vector and record together. The observation flag derives from the existing requested output and carries no Source authority. No reader-buffer reference escapes. See the revision at `:41`, `:56`, `:58`, `:60`, `:61`.

The enclosing Ruby and pending observations remain local until the existing whole-Ruby success guard and raw completion. A later fallback/error drops them without publishing a partially successful line. Missing rt, a successfully parsed empty Start/End rt, rejected Empty rt/base and empty-base whole fallback retain distinct dispositions. This matches the actual current assignment and final commit structure at frozen `prepared/ruby.rs:615`, `:628`, `:673`, `:698`. See the revision at `:63`, `:65`, `:67`.

## Q384 complete relationship and actual coverage

validate_ruby_run_line now receives the actual whole run slice, full fact vector, fixed line kind, projection record and available real registry. It can compare all three logical lengths independently of a single encountered slot. It validates coverage, the entire sorted/unique Field roster and None/Some classification before per-slot use. validate_field_slot is explicitly narrowed to a single marked interval/source/map check after whole-line success. These inputs resolve v1's cardinality gap without exposing FieldSource or manufacturing empty run observations. See the revision at `:95`, `:108`, `:109`, `:110`, `:111`, `:112`, `:126`, `:128`.

The adjacent-or-exact-repeated rule matches the actual core. Completed Fields sharing a physical run are merged into one group before reversed splicing. The core then replaces that group's coverage with repeated copies of coverage[start].start..coverage[end].end, one per replacement run. Starting from physical index..index+1, nonoverlapping groups remain adjacent, while logical members of one group have identical coverage. It does not require disjoint intervals after splitting or forbid a legitimate repeated group. See frozen `prepared/text.rs:16101`, `:16110`, `:16118`, `:16392` and the revision at `:35`, `:110`.

Producer-created weak witnesses and same-operation registry membership remain necessary for actual projected Fields. A record is not inferred from FieldForm, equal bytes or absent facts. source_map is the existing exact source-Arc lookup, with length bound at registration, rather than an invented origin or a has_word_inputs classifier. Strict Some raw/Text/Ruby checks remain additional obligations. See frozen `prepared/text.rs:2744`, `:2916`, `prepared/document.rs:5628`, `:5658`, and the revision at `:104`, `:112`, `:113`.

## Q380 actual clone reconciliation

The registry-bearing clone signature has a real production provider: field_span_runs already receives origins independently of property collection. Existing direct control callers have actual helper operations. Complete OLD and NEW line classification occurs before slot handling. Some facts keep their original actual clone/raw allocation forwarding and downstream checks. Witnessed None slots require the exact synthetic carrier and same source witness/map on both sides, with no fictitious raw fact or comparison-shape registration. This addresses the existing helper's Some-required loop without weakening its allocation checks. See frozen `prepared/text.rs:17333`, `:17534`, and revision2 at `:293`, `:300`, `:302`, `:306`, `:307`, `:311`.

The new negative matrix covers independent cardinality, coverage, roster, source/registry and fact-kind mismatches, plus a real clone with projected Fields in both lines. These are source/runtime obligations, not executed outcomes or permission to alter the accepted20 controls. See the revision at `:313`.

## No-input and compatibility boundaries

Optional registry denotes actual availability, not XML role or ordinary/scoped authority. Registry None cannot validate a projected Field or create a registry/map. Ordinary byte-only parsing still runs the canonical projection with no new Original/Word credit; observation requests must remain separate from authority. The strict registry-backed line validator is placed at returned-read/actual clone consumption, not as an eager requirement on ordinary parsing. Source review must verify input=None with facts disabled and enabled, including fieldless/opaque/partial cases, without inventing a collector or turning unavailable provenance into an undeclared read refusal. Existing WordProjectionSourceMaps itself has a mandatory registry, so the actual implementation must preserve independent observation transport when that source-map collector is absent. See frozen `prepared/text.rs:15461`, `:15479`, the revision at `:27`, `:31`, `:56`, `:104`, `:128`, `:302`.

Ordinary/Borrowed work ownership remains independent of XmlWriteRole. Lazy ordinary inner-Field initialization preserves prior ordinary actions, while parent operations and existing CT_P initialization retain their actual order. Authored-run validation explicitly permits newly supported typed inner-Field normalization/resource errors before a parent operation exists. It does not alter the old fieldless/raw/partial domain or transfer validation work/registry/receipts as parent funding. The actual source_bytes measurement remains its existing validation-XML measurement. See revision2 at `:196`, `:212`, `:216`, `:234`, `:240`, `:242`, `:246`, and frozen `prepared/text.rs:6542`, `:6602`, `:9215`, `:9245`.

Current path/COW/physical-clone distinctions and reached whole-Ruby retirement remain intact. No baseline traversal, synthetic child consumption or general removal-lock rule is selected. The single preparation/selected-simple guard/emission factoring remains explicit source-review work. A unit-return predicate alone is not credited as implemented shared preparation, nor is this acknowledged work automatically another design defect. See the revision at `:263`, `:267`, `:278`, `:280`, `:326`, `:334`, `:356`.

## Remaining readiness

Root still owns source selection and reconciliation of the adopted ordinary-validation/Q382 domains. Actual changed-source review must verify the new parser result and atomic parent assignments, observation-without-authority paths, every registry caller, both line validations, real shared-span output, paired current/COW/receipts, selected-simple refusal before installation and retirement error order. Missing actual source/registry, an outside-file adaptation, new origin/allowance or changed old admission/error policy remains a concrete stop. The proposed four-file boundary is not a completed source proof.

All controls, Q370 publication, full B1-B4, source/copy/resource/error closure, Native/export and formal/final gates remain pending. Only this fresh report was written. No source/proposal/plan edit, compiler or runtime action occurred. Review ended without remediation.
