# F-X357, child projection contract triage, pass 1

**Reviewer**: /root/contract_360_fresh, actual nonauthor of the F357 prototype and its fixtures.

**Scope**: Bounded independent caller and test-premise escalation. Frozen styles b3165284, current canonical F357 draft f98cf0ea and the actual paragraph_properties/properties/run_properties callers. This is not full B2/API approval or an implementation microscope.

**Verdict**: 2 known test-premise defects, 0 new shipping defects, 0 smells, 0 nitpicks. The already demonstrated run/border missing-record RED remains separately attributed unfinished B2 evidence.

## Defects

### D1, the paragraph positive fixture assumes a Start keepNext assignment that has no caller

`/private/tmp/s961-f357-children-tests19/styles-frozen.rs:5341`

The first unchanged row supplies an earlier Empty keepNext false and a later immediately closed Start keepNext, then asserts Some(true). Actual compiler0/test execution reaches Some(false) versus Some(true). The later Start owner does not replace the semantic value. Both nonempty and immediately closed started keepNext bypass ppr_toggle_slot because keepNext is absent from PPR_MODELED_TOGGLES and ppr_toggle_field_mut. They reach the generic raw branch. The general explicit-empty helper is not their caller. See `crates/rdocx-oxml/src/paragraph_properties.rs:920`, `:940`, `:2667`, `:2696`. This is a known invalid fixture premise, not paragraph semantic RED or a requested parser repair. All later paragraph row/vector assertions remain unreached.

### D2, the carrier test assumes metadata that the special Empty keepNext branch never records

`/private/tmp/s961-f357-children-tests19/styles-frozen.rs:5360`

The selected-Empty row correctly reaches keep_next Some(true), then incorrectly requires one modeled attribute carrier. Actual count is zero. The special Empty keepNext branch assigns only the bool at `crates/rdocx-oxml/src/paragraph_properties.rs:1024`. Carrier creation belongs to the separate listed-toggle branch at line1036, with record insertion at line1048. The later attributes, direct-fragment and desired omission assertions are unreached. The second two-Start row is also unreached. This is a known test-premise defect, not a carrier product RED.

## Smells

0 smells found in this bounded scope.

## Nitpicks

0 nitpicks found.

## Actual caller and particle distinctions

The source confirms tests19's corrected explanation. Tests18's earlier explanation incorrectly attributed nonempty keepNext to the general explicit-empty gate. The actual reason is its exclusion from the listed-toggle dispatch. No runtime event/capture trace is needed to infer a missing caller, and none was executed here.

For listed contextualSpacing, qualified Start executes capture, then accepts only an immediately following End through the existing helper. Whitespace, comments, PI or child content do not satisfy that exact helper. Qualified Empty has its separate actual branch. Both accepted branches assign contextual_spacing and install a candidate. Foreign roots do not assign it. See `crates/rdocx-oxml/src/paragraph_properties.rs:920`, `:1036`, `:2678` and `crates/rdocx-oxml/src/run_properties.rs:2519`. This parser policy is not changed by F357 and is not a new schema-validity claim.

Candidate replacement demotes prior carriers to duplicate flags. After parsing, a final candidate with no unsupported attribute is removed. The final retained carrier, if any, supplies non-val attributes to generated Empty output. Earlier duplicate raw replay depends on whether the modeled value remains present. Effective raw positions anchor surrounding retained records relative to the actual carrier. These are different roles from the last XML spelling or a synthetic f:slot label. See `crates/rdocx-oxml/src/properties.rs:305`, `:327`, `:375` and `crates/rdocx-oxml/src/paragraph_properties.rs:1157`, `:2232`, `:2293`, `:2410`.

The styles path adds another distinction. parse_style_rpr explicitly converts listed qualified scalar headers into Empty events before the actual run-property reader, which makes the nonempty b fixture a valid typed run input. It does not perform that conversion for paragraph properties. Styles merge computes changed names from actual conservative parsed/generated children and selects the last qualified child for each name. Its scalar-attribute special-case list includes keepNext but excludes contextualSpacing, whose changed output uses the later generic selected replacement branch. Thus a generic carrier test cannot predict the full style merge's anchor by borrowing keepNext or run-b behavior. See frozen styles `:1883`, `:2370`, `:2403`, `:2481`, `:2520`.

## Minimal discriminating next tests, proposed only

1. Correct only the positive paragraph premise to actual qualified Empty keepNext. Preserve earlier raw and foreign peers. Assert value and zero carrier metadata before testing omission membership. Keep the exact tests18 nonempty observation and add an immediate Start/End keepNext observation: both should preserve their raw owner and should not assign over the earlier false Empty value. No semantic fix is selected.
2. Use contextualSpacing for the carrier discriminator. With inherited Word/foreign bindings, use an earlier qualified false Start and final true Empty, then a separate final immediate Start/End variant. Give both actual qualified candidates a foreign attribute when testing retained carriers. Assert Some(true), exact final carrier, earlier duplicate flag, occurrence and replay behavior before serialization. LAST actual carrier should supply attributes in these setups, rather than the old keepNext test's assumed earlier carrier.
3. Add a final bare Empty contextualSpacing case with only the owned val attribute and inherited namespace binding. Do not add a marker or local namespace declaration to that final element, since either is an unsupported attribute and would change the carrier-retention branch. Assert final carrier removal, remaining earlier duplicate metadata and direct generated output from actual readback. Address this final owner by an independent physical range, not a marker that changes the test premise.
4. Add nonempty started contextualSpacing and foreign same-local-name controls beside a known semantic owner. Preserve their raw bytes and actual modeled value. Exercise Some(false), clear and absent-to-insert using the same existing writer, retaining its current duplicate/order behavior.
5. For each admitted carrier row inspect direct CT_PPr output, conservative CT_Style output and full CT_Styles output separately. Require actual value, attributes, duplicate presence, order and anchor observations before forming desired namespace ranges. contextualSpacing's generic changed-style merge can replace a different physical anchor from the direct property writer. If a conservative oddity appears, preserve it and report it rather than fixing or assigning it F357 omission membership.

A permitted record must identify the actual projected/emitted owner in its qualified immediate parent. Earlier raw duplicates, foreign peers, opaque descendants and started keepNext never acquire membership from local name, marker text or a correct outer property record. Expected output is the actual conservative buffer minus only independently bounded permitted declaration ranges. Existing full/fragment boundaries, clear behavior and schema order remain unchanged. These proposed tests have NOT been executed in this audit.

## Authenticated evidence and limits

Authenticated all listed files of tests19 MANIFEST3a8cfe989f50155391d4efbf1bd66164c600c11f70e51b6b80c1572f7503fde5, tests18 MANIFESTad7d7472ef0ed1d187d7669e24122c3b9a1ee60cd7c03d794dbc0d4ac323afa9 and product17 MANIFESTe183665b45034a44c31117c113872e5a7b3f7fecb778950f6ecf5ea021237ec2. Their actual manifest sizes are22,20 and21 files respectively. Tests19 frozen styles SHA256 b31652845841f581fc88efaf2861f6677b2f63ef34756605aeba0c732c1b12b3. All5018 private-tree catalog entries still match. The three inspected canonical lower caller files match their frozen catalog hashes exactly. Core QName exposure is outside this caller triage and no new qualification is inferred from it.

Tests19 compiler0 and exact21-test membership lead to actual child101 with17PASS and4FAIL. The16 earlier functions pass. Nonempty keepNext observation passes with Some(false) and exact raw retention. Run and border groups each reach all six rows, retain identical tests18 complete vectors, and fail their final desired omission assertion for unchanged/changed/insert/alias while clear/unprojected comparisons pass. Those genuine known missing-record regressions remain valid. The two paragraph failures are D1/D2 setup premises, not equivalent product evidence. The executed lower artifact is036e29bbd08daf0dd0389d762c188cdd0c818b86cbd712fe0ee2f9dabdab7530. No older artifact is relabeled current.

No Cargo, executable replay, Source edit, test repair, formatting or evidence-packet write occurred. Only this report was written. Full child/table/border family coverage, publication work/error accounting, Native consumers, API decisions,15mutants, strict scoped checks,49baseline comparisons, Source/Word/bindings/CI/F286/SemVer and final verification/review remain pending. No new shipping defect is established by the known premise failures. All ownership is returned and this review ends here.
