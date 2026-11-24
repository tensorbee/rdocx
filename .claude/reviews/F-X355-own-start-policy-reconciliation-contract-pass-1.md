# F355 own-start policy reconciliation, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Focus and independence

Reviewed only Q602's reconciliation at .claude/plans/F-X355-design.md:1427 through1437, its matching progress/note and the corrected Empty sentence at plan1369. I authored neither the reconciliation nor the source author's preserved partials. Earlier Q592/Q599/Q601 assessments remain separate. Only this report was written. No source/live edit, Cargo, binary, target, helper/controller/process, held-tree or remote work occurred.

The new section matches in both current mirrors,2766B, SHAa73c825401eaf1437b543ad42109cdecc6a127fe98da5d62ef095475a2685756. Its governing note is exactly that section plus two leading separator newlines. Direct retained X hash matches86bc70090aac3a85336ec2377dd81a661c5d7c64b2f4beea4fb5a85e13d58f33, the body-control-source/fixed text.rs image.

## Earlier selected input semantics

Immutable .claude/scratch/F-X355-owner-start-contract-20261121/OWNER-START-CONTRACT.md:81 requires decoded full declaration names, xmlns or xmlns:NCName, and decoded URI strings. Its:83 rejects a second identical request name even when URI-equal, preserves an equal already-owned declaration verbatim and refuses a conflicting owned URI. The retained current-design-20261120/CONTRACT-REVISION-RECOMMENDATION.md:37 repeats those rules. Q602 makes those selected semantics explicit rather than choosing a new namespace model policy.

Requiring namespace-declaration kind in addition to Q599's exact one-key fragment shape is necessary. A valid ordinary XML attribute could otherwise pass the generic strict lexical validator while failing this API's narrower input contract. Full names are not bare prefixes, and neither name sorting nor equal-value deduplication may erase the second-occurrence error. Existing root declarations must be compared by actual decoded URI, without normalizing away their retained lexical spelling. Only missing declarations append, in caller order. See plan1431.

## Decimal encoding and actual producers

Immutable OWNER-START-CONTRACT.md:85 through87 already selects private decimal escaping for these additions. Actual X:5210 escaped_attribute_len measures the attribute selector and X:5229 append_escaped_attribute emits TAB/LF/CR as decimal references. The generic namespace branch at X:5221 through5243 intentionally uses the separate source/text selector. Q602 correctly leaves that branch unchanged.

Actual X:5692 push_raw accepts an already encoded value, checks name plus four syntax bytes plus encoded length, performs its existing emission reservation when present, and copies the attribute into the real start. Thus checked decimal encoding followed by push_raw is the concrete existing path for the new additions. Calling generic push would not establish the required decimal behavior. Applying the same representation to the Q599 input fragment also lets its lexical/namespace check assess the requested logical URI, rather than a literal TAB/LF/CR normalized to spaces.

Both temporary encoded bytes and their copy into the start remain real storage/work. Immutable OWNER-START-CONTRACT.md:87 explicitly states that the actual root's emission=None path does not establish a Field reservation for the new temporary buffer. Q602 does not claim otherwise. It retains the requirement for actual compatible reservation or complete admitted-size allocation derivation and counts fragment/parser/scope work. A checked length alone is not operation credit, and no new allowance or arbitrary cap is granted. See plan1433.

## Empty and Start behavior

Actual X:22331 preserves model admission before the Empty predicate. The old Empty Source branch qualifies, while Publication restores the Word binding and emits Empty. Immutable OWNER-START-CONTRACT.md:89 already requires a nonempty new own plan to qualify that actual Empty start even in Publication, because an added declaration may change its QName's binding. The corrected current sentence at plan1369 and Q602 at1435 now preserve legacy None/empty-plan behavior while selecting real qualification for the nonempty requested plan.

This distinction preserves the generated Word paragraph namespace and opaque foreign bindings through the existing substantive qualifier. It does not stage prospective declarations as ancestors. Nonempty paragraphs still process old root records and paraId before additions, qualification and own/child scope derivation, with the actual returned prefix governing their end QName. No alternate paragraph emitter or changed generic namespace selector is proposed.

An empty own-declaration plan for a valid target is not Some(empty targets). The latter remains the separately selected Q431 missing-target error. Q378 still governs reached own-input timing before qualification/descendants, Q599 supplies the lexical input check and Q601 supplies named-control invocation. Target/scope Pending remains deferred behind the complete old enclosing Results. These error schedules are not conflated by the reconciliation.

No further header policy decision blocking this selected reconciliation was identified. Actual encoding/shape implementation, Empty/Start/Publication and decoded-equality controls, exact reservation/size proof, caller borrowing, source preservation and runtime remain future gates. No available API, namespace model change, provider/funding/full B1-B2 or formal/final acceptance follows. Review phase ends here without remediation.
