# F391 working pass 4

Defects: 0. Smells: 0. Nitpicks: 0. Q1255/Q1256/Q1257 are closed at source level. Actual successor strict-lint qualification is pending at this report.

Authenticated all fifteen Source9 payloads against manifest `fa5015a2766b68288b0be37c6ec6ad9614378b2f10865f94b9095790b833f5bf`. Frozen comparison is `c2c356413c0296eb93bf1de27a0cecd383ae73de98e6070eae562b1606c0ee05` and revision is `4acc8bac81e01b2ccfa7da2e8f5d344e8645c252cf46ca189d9fca522189083a`. Reviewed these changed bytes relative to Source8 and cumulative working pass3, not a confirmation audit of unchanged product code.

The comparison after-image is exactly the before-image with `target=-7` spaced as `target = -7` in the signed-id fixture (`crates/rdocx/src/comparison.rs:32365`, represented by Source9 comparison.rs.fixed). It changes neither assignment nor the literal/physical id substitutions or assertions.

OrdinaryNoteRevisions names precisely the existing concrete Vec of physical range and RevisionMetadata tuples (`crates/rdocx/src/revision.rs:226`, represented by Source9 revision.rs.fixed). Its two actual consumers are the existing shape field and reference-revision return signature. There is no wrapper, new generic, allocation, visibility expansion or API behavior change. The data layout, ownership and callers remain the same.

The marker condition at revision.rs:1973 preserves short-circuit evaluation exactly. marker.replace runs once only for footnoteRef, before the same is_some test and early None return. Other scalars still bypass that mutation. Duplicate-marker refusal, mutation order and subsequent scalar recording are unchanged. No suppression was introduced.

Independently reconstructed both complete after-images from precisely the disclosed spelling/type/condition edits and matched their hashes. All other code, fixture bytes, predicates and meaningful assertions are exact. Thus prior actual ordinary regressions, corrected unsafe16, complete selector/M03 sensitivity and the other nine product faults plus separate M11 validation sensitivity remain semantically applicable. Their original actual artifacts are not relabeled as Source9 artifacts. A functional replay solely for these lint spellings is not required.

The prior actual scoped epoch remains fmt0/clippy101 under manifest `609df4a1e3339593e873e7b6aa1135eb5386dfc19de7b7b376c09d1f1142b6e8`. The source correction does not turn that failure into a pass. Root's successor strict run is still pending here. No compiler, runtime, source, plan, scratch, Git, target or UI operation was performed by this review.

All unaffected cumulative source/HLD/caller review scope carries forward. Installed/CLI, original contributor/native deletion/repaired Word/SDK, original F287, full integration and final riders remain due. This report grants neither full feature completion nor provider-prefix credit.

END. Review-only lease released.
