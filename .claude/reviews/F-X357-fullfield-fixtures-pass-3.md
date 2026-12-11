# F-X357, full-field fixture corrections, pass 3

**Verdict**: 1 defect, 0 smells, 0 nitpicks. D1 is the actual Q1267 test-helper compiler failure. No further supported oracle defect is established. Native27 does not qualify the intended corrected behavior.

Authenticated all15 members of worker357 .claude/scratch/F-X357-Q1260-Q1264-Q1266-fixed1-20261128, manifest028951bbbb00e620248bc63994fafec47b81e5f90725f0b0ce50c344c3d8613c. Current styles.rs.after SHA465e0df42dc56c1a9aaa0b522f73097ad84b65dcadda2750b866ef1316322c74. Reviewed fixture/oracle changes against immutable old producer/attribute behavior and the ended Native26 findings. The separate reviewer owns the two product flags, concrete role alias and six added nested controls. This report does not duplicate that product approval.

## Defect

### D1, Q1267, namespace-aware oracle uses a method on the wrong receiver

`crates/rdocx-oxml/src/styles.rs:12767`

The new canonical carrier oracle calls reader.resolve_attribute(attr.key) on NsReader. The locked quick-xml0.41.0 provides that method on NamespaceResolver, not NsReader. Actual Native27 LIB21092 exits101 with E0599 at precisely this expression. The diagnostic is retained in LIB.stdout as a compiler-message, with the actual error summary in LIB.stderr. No test body or corrected fixture assertion executes.

The pinned existing resolver API is reader.resolver().resolve_attribute(attr.key). Using that actual receiver preserves the intended expanded-attribute lookup and does not require a namespace-policy change. This is a test-source compilation correction for a later remediation phase, not a product failure or permission to weaken the oracle.

## Fixture assessment

Q1265's intended correction is bounded. full_styles_has_qualified_carrier_value at12751 uses an ordinary NsReader over the actual emitted plan. It requires the actual expanded Word root with the specified local name, resolves the attribute to urn:raw plus keep, decodes its value as A and requires an actual planner-owned root at that opening position. It does not accept an arbitrary global A substring. The shared field helper at12902 applies this semantic check only for canonical expected owners whose fixture contains the numeric entity. Selected/raw paths retain the literal entity-spelling assertion. Exact ordinary-unit byte equality and the independent raw-descendant/parent/unit checks remain in place. Thus the intended boundary follows the old language reader's decoded values and ordinary writer rather than changing the product to preserve canonical input spelling. Its implementation is blocked by D1 before execution.

Q1266 now constructs four actual empty final roots, rFonts/lang/spacing/ind, in each main/default context at15492. Empty roots contain no assigning attributes through the existing actual reader branches. Each normal input has an independently read baseline omitting that peer, with the same opaque sibling. Tests compare full typed projections, verify font/language carrier state remains unchanged for no-assignment variants, and independently compare PPr raw carrier bytes for spacing/indent at15662. Eight such contexts require the prior successful contributor as physical winner and keep the empty root unowned.

Four added font/language main/default variants place a real x:keep attribute on the last root. These intentionally expect actual assignment, require the stored carrier's name/value and select that final physical root. This preserves the previously misunderstood unknown-attribute behavior rather than redefining it as unassigned. All12 cases retain ordinary-byte equality, exactly one expected physical owner, actual opaque-descendant exclusion and complete-unit qualification. No later fixture is called passed merely because its source exists.

Independently compared the complete five literal field-roster functions and the complete four-caller color function before/after. They are byte-exact, preserving165 declared fields,301 planned family contexts and the original four color inputs/assertions. The shared corrected oracle changes how those unchanged canonical fixtures are checked, not their roster or expected ownership. The partial-group cohort explicitly counts12, eight no-assignment plus four attribute-assignment positives. No promised family or opaque exclusion was silently dropped.

## Actual Native27 boundary

Authenticated all13 payloads of worker357 .claude/scratch/F-X357-full-field-native27-results-20261128, manifestb5b0ce33a5c06b85bc880c19b6bbaf6ed1f4b5e91cb3aca8cbb7d283ee121759. The sole actual LIB receipt matches RESULTS exactly, started and waited with exit101. No new artifact is produced. All eight catalogues and eight bodies are explicitly unvisited. Fatal records the real compiler failure, final_error is null. Initial/LIB PRE/POST/final source229, external configuration, membership and retained-environment guards match, respecting the POST guard/error envelope.

Consequently zero of301 corrected field contexts, zero of23 nested/129 member discriminators or six added coextensive controls, zero of4 color callers and zero of12 partial-group cases are executed in this epoch. Prior actual Native26 outcomes remain their own failed OLD evidence. Current source intentions, parser plausibility or pending ledgers do not supply GREEN or repair credit. The epoch remains failed.

## Smells

0.

## Nitpicks

0.

B1 remains off. Full feature, Native consumers, meaningful mutations, scoped, Source/resource and all final Word/SDK/hash/installed/CI gates remain pending. No source, plan, progress, scratch, compiler, target or UI operation was performed. Only this canonical review was written. End this pass before remediation.

END. Report-only lease released.
