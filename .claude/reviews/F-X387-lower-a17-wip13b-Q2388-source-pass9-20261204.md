# F387 Q2388 applied source, pass 9

Defects: 0. Smells: 0. Nitpicks: 0.

Independent affected review of the different author's actual WIP14 six-byte repair. Read the applied HANDOVER first. Reviewed the real frozen source and beforeimage, exact phase patches, preservation/caller evidence and complete42-member manifest. No moving worker or draft was substituted. The review concerns only the two private tuple repairs and their actual virtual-parent context. It does not reaward unrelated WIP13 implementation acceptance.

## Applied material

Checkpoint prefix P is `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/Q2326-LOWER-A-IMPLEMENTATION1-20261204/CHECKPOINT-LOWER-A17-WIP14-Q2388-ORDERED-RESULT-BASE-20261204`. Manifest13747 bytes SHA-256 `6d6f16e99db64171e60dc2b94a4736f06dd975b97c67f60837d8da14193d2172` authenticates all42 repository-relative members with PROJECT base. Independently authenticated every member. Actual text3086249 bytes SHA-256 `12d17b9fa39e9a81a2108f03daeac0301e71e1b4a043b4ed6e765becb9b8e9cc` differs from text.rs.BEFORE by exactly two additions of `, 0`, six bytes total. Independently applied both complete phase patches and recovered exact before/after files.

The operative canonical remains1852529 bytes SHA-256 `3119b43b5cb3365a16befc11fa62c86720eb8aa47fb5607ed7d9779bd3e56932`. This is an existing approved context-transport compile repair, no new product scope or source grant. The whole old test module is unchanged. Since the exact inverse recovers the entire beforeimage and both changed sites precede the tests, every old text body/assertion remains byte exact. The42-member material retains all16 other whole sources,7109 tracked/modes,355 source/modes,30 configurations,5 HLD files, raw/NUL index and23 selector/caller evidence. See P/ALL23-BODY-PRESERVATION.json:2 and P/CALLER-APPLICABILITY.json:2. These are frozen source facts, not runtime credit.

## Actual parent ordinal and callers

`P/SOURCE/crates/rdocx-oxml/src/text.rs:4027` resets the result event vector to an empty Vec, then pushes the virtual ResultRoot Open with parentNone. push_context at4016 obtains its index from the vector length before insertion, so this root has index0 if storage succeeds. Failure makes context unavailable, not another healthy ordinal. result_end at4036 refers to the same opening0.

`P/SOURCE/crates/rdocx-oxml/src/text.rs:21145` calls that actual result_start for this invocation before enter_capture at21152. The capture mapping covers only the old selected raw slice inside the generated paragraph shell. enter_capture at4286 changes source-coordinate mapping and failure state, rather than pushing a new root event. Consequently the third tuple operand0 is the actual virtual ResultRoot index, not a guessed physical paragraph index or a lookup learned from a model.

The mapped branch now passes `(context, xml.as_slice(), 0)` at `P/SOURCE/crates/rdocx-oxml/src/text.rs:21164`. The unmapped branch passes the same actual virtual-parent operand at21176. WordParagraphReadOutput declares the existing three-member type at23738. The actual CT_P reader destructures the context/source/parent triple at30786 and forwards input_parent to real child event imports, including30983 and31118. It does not turn the generated shell into a physical source root. Source-copy coverage, selected raw range and synthetic-shell distinction remain the pre-existing ones.

Only tuple shape changed. Existing producer moves, mapped cursor arguments, ordinary None and default output members are exact. None still constructs no tuple and does not evaluate an independent context producer. No new parser, source buffer, observer, work increment, allowance, public API or Source authority is introduced. The pre-existing paragraph Result, capture restoration and successful result_end/failure unavailability sequence at21181 remains exact. No broader restoration guarantee is newly inferred from this narrow repair.

## Qualification limits

The preserved Root28554/5dddcf BUILD101 is historical compiler feedback. The new source remains UNCOMPILED/UNRUN. It requires Root's fresh source/receipt/role/ENV preflight and actual compiler/catalogue/body gate. All23 bodies are preserved, but this report supplies no PASS or sensitivity result. GeneralComplex-parent grouped transport remains unfinished as explicitly stated in P/HANDOVER.md:21. Full A, Native B, public/client/API/HLD/resource/provider and sprint-final gates remain pending.

No concrete correctness, contract, preservation, panic or structural finding was found in the affected repair. No new findings were manufactured from unrelated unfinished scope. P citations above denote the complete checkpoint prefix stated earlier.

Only this review file was written. No source/scratch/state/progress/canonical edit, helper/template import or execution, Cargo/formatter, ENV/tool/target/binary, runtime/process/network or held-tree action occurred. Review ENDED, no remediation or execution authority.
