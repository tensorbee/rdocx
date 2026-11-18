# F-X387 characterization protocol pass 7

## Verdict and independence

1 defect. 1 smell. 0 nitpicks. The Source7 packet is not source-clean. Its full physical directory delta guard rejects an allowed root size change, and the input-control grant template omits a required output-root field. No application, syntax, control, runtime or feature qualification follows.

I am a fresh independent reviewer. I authored none of the current or inherited application/controller/input-control source, Rust fixtures, metadata producers, Root records or actual results. I read HANDOVER first, repository guidance, the generated microscope adapter and canonical command, the sole draft F387 plan, current sprint/backlog status, progress, lineage/recovery handovers and packet contracts. This is review of a private characterization proposal under Root orchestration, not implementation completion or product design approval.

The pre-read phase made no file writes. Root then granted the sole canonical writer lease for this exact code-consumed report path. Only this report was written. Other activity was read-only text/JSON/hash/stat inspection. No candidate parser, AST, compilation, import, function, control, observer, application, process probe, Cargo, grant, adoption, source repair, Git mutation, network or cleanup occurred. Private environment values and personal custody-root details are omitted.

Let P denote `/private/tmp/s961-f387-characterization-proposal7`, A denote `/private/tmp/s961-f387-restart68-source-author1`, B denote P/PREDECESSOR6 and L denote `/private/tmp/s961-f387-restart68-lineage1`. C denotes permanent checkpoint `S961-CODEX-RESTART-20261118-68` under the custody root identified by the sprint handover. These archived identities are documentary, not restored live Source2 actors.

## Defect

### D1. Directory delta allowlist uses size while the physical schema uses bytes

P/apply_same_tree.py:374 emits each directory's st_size under the key bytes at :377. PHYSICAL_DIR_KEYS at :345 and physical_rows at :391 enforce that exact full-row schema. There is no size key in a valid directory row.

verify_application_delta at P/apply_same_tree.py:509 instead allows size, mtime_ns and ctime_ns for the root and crates/rdocx/src. Its comparison at :510 therefore still compares bytes exactly for those directories. This contradicts the permitted directory size change stated in P/PROTOCOL.md:7 and SOURCE7-PROTOCOL-CONTRACT.json's exact_fullrow_delta contract.

A valid fresh Base whose root directory st_size changes when the new application receipt is added is a counterexample. The actual comparison replacement occurs at P/apply_same_tree.py:580. The new root receipt is exclusively published at :582. The following actual physical observation includes the new root bytes value, and :584 rejects it as undeclared directory change. Source and receipt have already changed, but the external after catalog at :588 and success output are not reached. This is a source-derived conditional failure, not an executed application result.

Recommendation: reconcile the allowed directory fields with the actual physical-row schema. Permit the declared bytes/mtime_ns/ctime_ns changes only for the two named directories. Keep exact membership and all directory identity, mode, owner, link-count and unrelated metadata checks. Add a meaningful qualification case with an actual post-publication root size change and negative companions for undeclared directory changes. Do not broaden the allowlist or accept an earlier catalog as the after observation.

Root reserved Q279 for disposition of this concrete field invariant. This reviewer does not allocate an ID or authorize remediation.

## Smell

### S1. Input-control grant template omits the mandatory control output contract

P/input_binding_controls.py:463 unconditionally reads g['control_root']. At :464 it requires an immediate child of `/private/tmp` whose name starts with `s961-f387-source6-input-controls-`, then :465 requires absence and creates that root. This is a concrete current consumer requirement, even though the executable belongs to Source7.

P/ROOT-INPUT45-GRANT.template.json:50 through :60 lists the template's remaining actual fields and authority flags without any control_root field or accepted-root declaration. A producer that fills the template's declared actual fields and authorizes the finite schedule can pass bootstrap_inputs at P/input_binding_controls.py:306, then encounter KeyError at :463 before any case. The producer would need to add an extra field by discovering the requirement in source. There is no current grant or observed runtime failure here, which is why this is a contract smell rather than a claimed executed defect.

Recommendation: include the required unissued control_root field and its exact accepted namespace in the current grant contract, then reconcile future Root issuance with that same consumer condition before permission is issued. Keeping the existing accepted prefix is sufficient. Any namespace change must update all relevant consumers and declarations together. Future actual root identities and authority remain unissued. Do not infer a valid output root from the proposal revision number.

Root owns any separate registration for this smell. Q278 belongs to the unrelated F375 actual output-root failure and is not reused here.

## Complete source and custody inspected

The three current programs total 95,913 bytes and 1,659 lines. I read all three, including the inherited descriptor/path/bootstrap helpers, application lineage and mutation sequence, production and material-only controller guards, artifact/archive/discovery/run path, every literal input family and all result/error/finalization branches.

| Current evidence | SHA-256 |
| --- | --- |
| P/HANDOVER.md | `648fa14a72c2b2b7825fd9a81be725a76c29c3038e9c50f9390486d5c540fc8b` |
| P/MANIFEST.json | `8b0b2ef3dad65781c5e32aaf4521b3c7a670b7881f8f721e9638fa9e59fd0fe7` |
| P/apply_same_tree.py | `197f99371c767c34f2d09aa582106126bbc20f46613f4ce8a31f46b1ac7b0c48` |
| P/controller.py | `38066150ce739320a2c4846ccc5e67d877260c55377221d0059214ace595c998` |
| P/input_binding_controls.py | `ed3c93e7709f4b6e330f2581aa4658eb159c3b5de68979fb2dd5b062a7ef730e` |
| A/SOURCE7-FINAL-FREEZE1.json | `1e1759df3d29b2b3df8a1f8e89955c31c83171bce93400a202a23b1daed9d506` |
| A/SOURCE7-FINAL-HANDBACK1.json | `94594edc7ba6cab4c8dabf4accb4b404b2a0462ce89c453b37a5b202879882d8` |

All 3,767 payload rows, totaling 139,723,603 bytes, match actual hashes, sizes, permission and full modes, mtime/ctime, device/inode, ownership and single links. File membership is exact. All 267 descendant directory rows and the final freeze's 268 root-inclusive current facts match actual metadata. Manifest self-exclusion is explicit. Nine present actual nested path,row references in the current contract/applicability/templates match their complete current rows. The descriptive reference_schema is not an actual file reference.

Whole B preservation has 3,708 files, 134,028,630 bytes and 261 root-inclusive directories. I checked complete original/copy membership and actual full rows against A/SOURCE6-PRESERVATION1.json, exact byte/mode/mtime correspondence and distinct single-link file identities. The real copied-file observations and retained copy return are consistent with that preservation. This is metadata/custody evidence, not candidate execution.

Permanent manifest aa89127c6995de80ece9d9efdf22386088b5e25a58f7008e427e9e978e3ef40a is exact. I authenticated the eight selected archived program/Rust identity, edits, original and proposed-source rows against it, retaining actual copied ownership while treating stored device/inode history separately. The selected three inherited program hashes also match the lineage contract. This does not claim a new whole-checkpoint audit.

All seven complete current source/document pairs and fourteen directions match independently regenerated whole Unicode text-line forward/inverse diffs and their full before/after rows. Both separately attributed Q277-only derivations remain preserved. All copied Rust before files, literal fixtures, SOURCE-IDENTITY, SOURCE-EDITS, proposed comparison and test insertion are byte-identical to B. The full eleven-insertion reconstruction produces b3930016 from 23533230 and the entire inverse restores the original exactly. All 383 current canonical selected inputs independently match their recorded hashes, sizes and permission modes. This is byte correspondence, not Rust syntax or behavior proof.

## Protocol composition and retained boundaries

The new application no longer consumes the lost Source2 applied958 receipt. fresh_base_inputs at P/apply_same_tree.py:453 distinguishes the complete actual canonical tracked-file capture from the finite selected383 roster and full fresh actor file/directory catalog. It binds actual capture, assembly, independent assembly review and finite Root adoption, requires an absent application receipt, matches every full actor file against the canonical content/mode/mtime capture, checks independent file identities and verifies all current physical rows before mutation.

The status capture is explicit actual HEAD plus complete porcelain bytes, with no fabricated clean claim. CANONICAL-CAPTURE-PROPOSAL-NOT-BASE is documentary proposal evidence, not an input to this authority path. The future capture must use then-current facts rather than treating the historical 5,373 count or HEAD as fixed authority. Root capture/adoption remains an external genuine first-party premise, not something a sample issuer label establishes.

Application staging at P/apply_same_tree.py:559 retains complete source and receipt bytes before replacement. It checks staged mode/ownership, whole Base inputs, current packet, exact grant and root identities again. Only comparison is replaced, and the receipt is an exclusive first publication. The external after catalog avoids a self-row/root-mtime hash cycle. Failures retain actual staged/partial state and grant no success or automatic rollback. D1 prevents this intended sequence from being source-clean.

The production controller source_guard at P/controller.py:312 first authenticates the actual Root application adoption, references, receipt, actual review and retained external after catalog through application_adoption_inputs. It then calls substantive source_material_guard with selected-after rows derived from authenticated cached inputs. That helper checks actual Tree/Target/runtime roots, tools, receipt/source identity, complete physical actor, selected383 and config observations.

The three synthetic controller-source cases call the same material helper at P/input_binding_controls.py:437 with explicitly untrusted owned fixture rows. They do not fabricate Root adoption or exercise the production provenance wrapper. The application-source cases retain their declared check_source helper calls. Neither group supplies the missing full fresh-Base/application-wrapper qualification. The new protocol requirements explicitly retain that missingness rather than count an earlier proof refusal as a deeper control result.

The literal 45-case list and CASE_FAMILY dispatch remain exact. Both fixture-manifest producers now record actual current file facts. The 20 adverse IDs remain obligations with a future reviewed driver, including C2's unknown historical abort. No actual 45-case, 20-case, new-wrapper or Q277 mode/error driver result exists in this packet.

Q277's application write at P/apply_same_tree.py:259 and archive output at :292 establish each requested mode on the same actual returned descriptor inside the existing guarded body before writing/fsync. The archive retains separate input/output lifetimes and cleanup order. Controller records remain requested0600, and owned input fixtures remain0600 or0700. The real0755-under077 and fchmod-first/later-close controls are explicitly missing. Source inspection does not qualify those outcomes or universal resource/error custody.

Existing pinned locked/offline/jobs2 check/build, exact Cargo artifact/profile provenance, archive, positive selector discovery and actual helper-wait requirements remain separate production steps. The controller's classifier is byte-identical to B and requires the actual 34-frame inventory: five pairs, ten fact inputs, twenty comparisons and two negatives. Its hook and framing observations are explicitly not a public refusal, mandatory two-read/resource proof or product support pass. The complete unchanged test insertion separates raw input facts, prepared observations and actual public comparison calls.

The sole F387 plan remains draft and the sprint/backlog entry pending. Q194's bounded factual characterization is still a pre-approval blocker. F386's actual LOCAL completion/integrated ancestry, Q195's actual later comparison, all provider/product acceptance rows and the unchanged outside-support behavior remain separate. This review does not apply product changes or approve those contracts.

## Not found and remaining scope

No additional concrete defect or smell was identified in the inspected current source transformations, current program-row joins, literal family dispatch, eleven Rust insertions, Q277 descriptor placement or the explicit untrusted-material versus genuine-production distinction. No nitpicks are reported. The incomplete mode/fullwrapper control campaign is accurately labelled missing rather than passing.

The four future Tree, dedicated Target, runtime and Root source AUTH roots were absent at this audit. No actual Base assembly, application, syntax-only qualification, compiler/resource readiness, Native16/caller, control or runtime authority was created. Old receipts, grants, environments, physical identities and target caches are not reusable as fresh authority.

No application mode result, Source7 semantic observation, C2 repair, observer/OS/ABI qualification, provider LOCAL, NativeAll/PythonAll, Word16.115, installed binding, hash49, hosted CI, SemVer or sprint acceptance follows. Root must register/adopt the findings, enter a separate normal remediation phase and obtain a different complete successor review before actual application authority.

END. Assigned report only. Canonical writer lease returned after explicit prose check and report hash.
