# F-X343, design contract, pass 1

**Reviewed**: canonical revision 2 draft at sprint/s96.1 HEAD23b3df2c081555c1adc0069bc22a24ef1caa6d34, plan SHA-256cc42d8e5faca95ebbd1708d51a8f5fd9ec1141dd1e05790d83b049bc53a0c94f. Approved F334/F340 contracts, cited HLD04/HLD10/HLD14 clauses, current prototype sources and actual frozen design evidence were examined. The prototype product delta against its authenticated provider Base is two existing files,46insertions and22deletions. This is design contract review, not an implementation microscope or claim approval.

**Reviewer**: Codex independent agent /root/contract_337. The designer is the separate Codex INT agent /root. This reviewer made no product, plan, status, Cargo target or commit changes. Canonical output is this review only. Independent evidence is under /private/tmp/s961-f343-contract-c1/.claude/reviews/.

**Verdict**: 0 defects,0 smells,1 nitpick. No contract defect or smell was found. Resolve N1 before the user's required zero-nitpick endpoint. Approval remains INT's decision. Provider implementation, actual claim-source composition and final integrated acceptance remain pending.

## Defects

Zero.

## Smells

Zero.

## Nitpicks

### N1, repeated evidence counts in the three Q79 rows

`.claude/plans/F-X343-design.md:113`, `.claude/plans/F-X343-design.md:114`, `.claude/plans/F-X343-design.md:115`

Each row repeats the same unit-failure and public-change counts twice. Remove the duplicate phrase once from each row. The underlying counts are correct: one direct guard failure and zero original public-vector changes for each variant. This is documentation cleanup within F-X343, not another product finding.

## Scope and contract closure

Read CLAUDE.md, canonical WORKFLOW, complete design and microscope commands and their generated adapters. The adapters identify the corresponding canonical command hashes. This pass is the explicitly requested review of a pending design, so it neither changes F-X343 to in-progress nor applies implementation readiness to a draft.

The exact spec anchors describe current intended behavior: HLD04 pure styles append at2332 retains all old model/root/order/length conditions, HLD10 bibliography materialization at1502, generated tables at1530 and supported main-story TOC at2034. HLD14 F-X343 and Q79 at9685-9696 retain marked main/related/styles coverage and the valid append versus length-domain fallback distinction. The plan's HLD impact explicitly changes the current no-BOM append exclusion, rather than pretending that current spec already permits it.

F334 and F340 plans are approved. Their implementations are not both done, and F-X343 remains pending in both delivery records. The prototype is canonical822b88a6 plus approved provider prototypes, not current integrated F331/F337. The draft explicitly prohibits claim until actual provider completion and requires content-based composition and actual claim-Base assertion RED/GREEN. No current F331/F337 behavior, provider completion or F353/F362 result is borrowed as prototype evidence.

No new public Rust signature, binding, argument default, numeric unit, owner kind or live-handle rule is introduced. Existing Native methods remain the consumers. Python rebuild_toc delegates to Native through its existing candidate transaction at crates/rdocx-py/src/document.rs:17280, and CLI delegates at crates/rdocx-cli/src/commands.rs:2105. Bibliography and generated-table dedicated operations remain Native-only under their existing spec. This design does not broaden supported related TOC, bibliography or field-evaluation owners. Final binding and compatibility qualification is retained.

## Semantic and consumer audit

The offset invariant is concrete: use physical coordinates only when indexing or describing the complete original part. Fragment-relative dynamic_element_end, dynamic_element_slice and generated fragments keep their own coordinates. The existing three-byte helper remains the source of displacement, without a new parser or wrapper API.

Traced all eleven named scanner repairs and their consumers in the fixed export. TOC rebuild reaches scan_dynamic_table_spans, collect_simple_toc_diagnostics and simple_heading_toc_edit at field.rs:3720-3723, provisional/final scans at3877/3990/4024 and paragraph insertions at3917. inspect_toc_bookmarks reaches whole-paragraph and marker scans at11960-11961. Text-box enumeration, setters and cache publication reach word_txbx_paragraph_spans and the bound/typed ancestor checks at1686/1946/20246/20549/20669. legacy_story_paragraphs is shared by actual inventory and mutation callers at870/934/3228/3544/4062/4393. Modeled owner spans reach complete and bounded source consumers at document.rs:3652/10445. Styles publication consumes appended_styles_source_ranges at document.rs:32286. The plan preserves these caller policies instead of adding displacement to unrelated logical comparisons.

Inspected direct assertions rather than trusting guard totals. Diagnostic expected positions use String::find, independently of the edited scanner. Simple-heading edit tests supply independently found physical start/end coordinates and assert unchanged prefix/suffix. Bookmark markers compare each physical start tag, the whole-paragraph test validates the actual marked Sdt slice, and the text-box test compares its span against the actual whole-part paragraph bytes. The public Sdt rebuild test asserts entry count, existing Whole target reuse, prefix retention and reopened update. These reject two equally shifted producers that happen to agree.

The related guard executes all eight header/footer, marked/plain and legacy/REF combinations through actual Native APIs. The legacy half enumerates exactly one named slot, sets it, saves and reopens its new value. The REF half supplies a real main Target bookmark, requires target-new to replace old and preserves keep text and the prefix. It does not substitute the earlier non-evaluating TIME case for a successful mutation. Source inspection preserves the existing typed ancestor and general-context admission gates.

The marked append proof retains unchanged defaults, opaque records, every original style, identical decoded root declarations, canonical direct spelling, child order and the generated-length bound. The extended existing unit retains all original decline cases, including the original short Normal-only marked fixture, and independently constructs a valid marked append within the length domain. It asserts exact original prefix/tail, actual insertion, generated suffix, reread model, repeat flush and save/reopen. Unproved cases still compare with the exact full writer. F357's separate full-writer namespace defect is not silently repaired or credited here.

## Evidence authentication and independent checks

Authenticated all4960final fixed source/config/input hashes before and after this review's bounded executions. All match. Fixed field58efd88189925e17c27a3ce3a0a37cd93d849d2cbab68bdba2b7fea390a87116, document2630646b75a63e9a0e80c8eff1d2f89c577f9eefe19558dbc96557a9243be0bd and bibliography75a43100405ec404acdfd3fc896921c3d8b7809694c38f435cd1808f8aa4a05f match the final restoration and frozen product pins. Base and fixed test modules are byte-identical, so the eight-guard comparison tests the product delta rather than different assertions. FROZEN-DRAFT2 retains the earlier plan5ba0be02, while this review covers the later committed final-evidence draftcc42d8e5. Those plan identities are not conflated.

All11final-scoped receipt log hashes match. Recorded formatting, all-target/all-feature check, eight focused units and strict Clippy exit0 are consumed as authored evidence, not independent reruns. The actual adapter CLI exit2 from missing exported Git-root discovery remains retained. The unchanged explicit-root checker then exits0 with26adapters. No first-pass all-green or whole-suite result is inferred.

All13mutant retained unit/public artifacts and mutated-source hashes authenticate. Every per-variant restoration equals the final three-file source identity. Actual unit failure counts for Q1-Q7 are1,2,2,2,2,1,2, with original public-vector change counts14,3,3,0,0,14,0. Q9 passes units and changes16public records. Q10 fails one guard and changes21records. Q79a/Q79b/Q79c each fail one guard with zero original public-vector changes. Thus the direct-only and public-only kill labels are supported. All variants compiled. No build failure is counted as a semantic kill.

Q8-inherited-F340 is attributed separately. It passes the eight F343 guards and changes16of the original50public keys. The observer's extra B7-bibliography-repeat-first record produces51records because the first update refuses. There are no missing original keys. It is inherited SourceXml evidence, not a thirteenth F343-owned source repair or an invented normal fifty-first case.

Independently compared final observer logs with public7: both complete plain/marked logs are byte-equal. Independently compared all586XMLparts per mode, including127relationship parts: every final part equals the corresponding previous frozen output and parses with ElementTree. This is an additional XML parse check, not schema or Word validation. Marked/plain decomposition independently reproduces497equal,52BOM-only,37BOM-plus-declaration,0other. All586re-update parts per mode equal the previous re-update output. Exactly the same two T5 end-heading main parts grow67bytes. F359 owns this known repeated-update debt. It is not an idempotence success or an F343 regression. The first independent comparison selected only459.xml suffix files, then the preserved continuation added127.rels XML parts. The final count includes both and the partial comparison is not promoted to an all-part result.

Independently authenticated and replayed the retained guard7 unit copy SHA-256637eec7768469cbd16b971b1f97f36c68e83aedc6848361920b02fbdaa78ea04. Three exact tests passed individually: styles append positive/fallback, independently located diagnostics and actual related legacy/cache mutations. Each actual child exits0 with one asserting test passed. Artifact and all4960source inputs remain unchanged. These are independent copied-binary replays with RUST_MIN_STACK=8388608, not Cargo rebuilds, final-unit artifact claims or performance qualification.

Private review receipt AUTHENTICATION.json SHA-256c4c316a5eec613444efdaf5fbe6d7f0159d869453b46e8604d60808a29690ce9 binds those commands, cwd, exits, logs and input guards. COMPARISON-AUTHENTICATION.json SHA-2562fb81cd19bdb4661a1805ad8965553beefc7a045424bdb9b4a0f0b1fee7f3814 binds mutant authentication and the initial.xml-only comparison. ALLPARTS-CONTINUATION.json SHA-2565a3c623870510d5a16caeac8e733f5e2e59d2b4e44b62fbc1976f553a10634ea binds the complete586part comparison. No Cargo invocation, shared target, source fix or target write was performed.

## Pending acceptance and not found

The contract explicitly retains actual claim-source composition, asserted regression placement in the existing entrypoint, HLD updates, independent implementation microscope, required LOCAL evidence and final integrated verification. No existing broad, installed Python, Word/native application, RSS/timing, hash harness, hosted CI or three-host SemVer gate is claimed complete. The49baseline remains unchanged and must never be re-recorded for this story.

No defect or smell found in scope, callable API closure, displacement arithmetic, independent coordinate selection, shared caller admission, style fallback domain, XML namespace ownership, source accounting, artifact provenance or dependency ordering. No new outside product finding was confirmed. N1 is the only finding. End of this independent contract pass, ownership returns to INT without remediation or approval in this review.
