# F-X358 Q370 concrete callables contract review, pass 3

## Counts and disposition

Defects: 0. Smells: 0. Nitpicks: 0.

Revision3 provides a coherent six-file private contract and corrects Q385's incomplete caller inventory. The retained Q383/Q384 result and whole-line contracts remain coherent. Accept this as contract input for Root's separate source-selection decision. No source lease, public API, implementation, compiler/runtime result, Q370 closure or B1-B4 approval is granted by this review.

Reviewed the complete ruby_cow_review-authored `.claude/scratch/F-X358-ordinary-native-closure-20261120/Q370-CONCRETE-CALLABLE-SUPPLEMENT-v3.md`, SHA256 `449a19ceeb93c9be610be234df1db7fa2239bac22a0741bd9289dc6bf00cfc6d`, its full diff and pins, against actual retained sources and complete lower-source caller searches. All six live/retained source pairs and all six contract/review pins authenticate. The full v2-to-v3 diff reconstructs revision3 exactly. Earlier proposals and reports remain unchanged. My earlier author investigations are excluded from independent reapproval.

## Q385 caller completeness and registry authority

An independent search over the actual lower crate confirms eleven production returned_block_inputs calls: seven document calls, one revision call and three placeholder calls. It also confirms exactly three select_walk_words calls, and only the two actual Ruby line-parser consumers. Revision3 now accounts for those actual sites rather than treating the document-only list as complete. See the revision at `:362`, `:424`, `:425`, `:426`, `:427`, `:428`, `:429`, `:431`.

Revision refresh has the real operation work already. Its current Some(context) branch follows read_context_for, which upgrades the recorded weak registry and requires Arc identity with work.field_origins. Passing that registry into returned_block_inputs is available without changing refresh's signature or its four callers. The ordinary refresh remains its existing model_fields/scoped=false path and must not gain a read context. The new registry borrow is independent of the returned owner's lifetime and ends before mutable work/lease use. See `.claude/scratch/F-X358-ordinary-native-closure-20261120/Q370-v3-revision.rs.snapshot:821`, `:1275`, `:1285`, `:1310`, `:1358`, and revision3 at `:373`, `:389`, `:391`.

Placeholder transport is also concrete. template_replaceable_texts_in and template_row_texts_in already receive WordOperationWork, while TemplateWordRead.work is the separate TemplateCopyWork. Local Arc clones retain the existing registry identity across short work reborrows without constructing a registry or input. Both row-level returned inputs and per-paragraph selector calls can use that same Arc. See `.claude/scratch/F-X358-ordinary-native-closure-20261120/Q370-v3-placeholder.rs.snapshot:1124`, `:1131`, `:1145`, `:1392`, `:1400`, `:1463`, and frozen `prepared/document.rs:6001` in the Q379/Q380 source packet.

The textbox Ordinary early return remains before template operations. The Template context owns both actual Field work and copy work. Its matcher-none branch delegates to the work-bearing discovery function, while matcher-present builds the walk and calls the selector directly. Revision3 covers both and preserves their distinct work references. Top-level document callers already provide those real references. No new public lifetime or return type is required, and the registry is not retained by the returned event map. See the placeholder snapshot at `:3980`, `:3996`, `:4001`, `:4023`, `:4032`, frozen `prepared/document.rs:8052`, `:8169`, and revision3 at `:412`, `:413`, `:414`, `:416`, `:418`.

ScopedWordOperation's registry member and its field_work registry already share the same Arc at construction. That supports the proposed operation-owned argument sources without granting new identity. See frozen `prepared/document.rs:6168`, `:6170`. Any absent or mismatched registry remains a refusal/stop, not a default-registry fallback.

## Retained whole-line and lifecycle contracts

Q383's ParsedRubyLine owns runs and the paired facts/projection result. The two parent assignments replace the corresponding vector and record together, with whole-Ruby publication only after successful final guards/raw completion. Absent annotation, successful empty annotation, rejected Empty forms and empty-base raw fallback remain distinct. See revision3 at `:41`, `:56`, `:60`, `:61`, `:63`, `:65`, and frozen `prepared/ruby.rs:615`, `:628`, `:673`, `:698`.

Q384 validates actual current run/fact/coverage cardinality before slot classification. The adjacent-or-exact-repeated coverage rule remains consistent with the actual grouped reversed splice: overlapping physical Field groups are merged, then every replacement run receives the same group interval. Weak source witnesses and real registry membership justify only the actual projected None Field slots. Some slots retain full raw/Text/Ruby checks. See revision3 at `:95`, `:108`, `:110`, `:111`, `:112`, `:113`, `:128`, and frozen `prepared/text.rs:16101`, `:16392`.

The Q380 extension still validates both actual old/new lines before None handling, uses the supplied origins registry and preserves actual clone-pointer forwarding for Some facts. It does not register comparison shapes. Ordinary/no-input observations cannot gain authority from an optional registry, fabricated run fact or newly created collector. Exact observation transport when source maps are absent remains a source-review obligation, not permission to add an ordinary read refusal. See revision3 at `:27`, `:31`, `:104`, `:293`, `:300`, `:302`, `:306`, `:307`.

Ordinary/Borrowed work remains independent of XmlWriteRole. Existing parent operations and CT_P initialization keep their real order. Newly supported inner-Field normalization/resource failures during authored-run validation are explicit, while old fieldless/raw/partial behavior and validation-to-parent funding boundaries remain binding. Current COW/receipt paths stay distinct from physical Clone lists and comparison baselines. Whole-Ruby retirement remains a reached selected action rather than a general removal scan. See revision3 at `:196`, `:212`, `:234`, `:240`, `:246`, `:263`, `:267`, `:280`, `:334`.

## Controls and remaining source readiness

The proposed existing controls apply to the expanded caller slice. Actual row and matcher-none textbox bodies visit nested controls/revisions and check copy allowance9. The matcher-present textbox body supplies nonempty tokens across all five rows and compares ordinary/scoped output/count/errors, copied4 and unchanged source. The ordinary revision refresh control checks typed simple ownership and reopen, while the two checked revision controls distinguish successful context from ordinary/foreign/dead context. These are pertinent source applicability checks, not new runtime passes. See frozen `prepared/document.rs:33502`, `:33523`, `:32652`, `:33555`, `:33745`, the revision snapshot at `:3897`, and revision3 at `:437` through `:443`.

Changed-source review must verify actual caller reborrows, short lock/registry lifetimes, strict whole-line checks, no-input observation compatibility, current/clone/retirement paths and the single real preparation/guard/emission factor. The latter remains explicitly unfinished source work, without double normalization or a separate funded sizing/validation output. No pending implementation work is manufactured into another finding here.

The selected boundary is six existing lower files. Any required seventh file, missing real map/registry, new origin/allowance or changed old admission/error policy must return to Root. Full Q370 projection/publication/selected-simple/lock controls, source/copy/resource/error closure, Native/export, B1-B4 and final acceptance remain pending. The accepted20 metadata epoch is preserved and supplies no retroactive Q370 credit. See revision3 at `:354`, `:356`, `:443`, `:445`.

Only this fresh report was written. No source/proposal/plan edit, compiler or runtime action occurred. Review ended without remediation.
