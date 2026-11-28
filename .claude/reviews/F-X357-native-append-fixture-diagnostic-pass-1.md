# F-X357 Native append fixture diagnostic, pass 1

**Reviewed:** Actual Native36 runtime `.claude/scratch/F-X357-Native-consumers-native36-results-20261128` in worker357. All 106 members authenticated under manifest `4bedc3e73ade1c981d1882e95f2dcac53a82aafe7b77fae060f2b916af0d6cae`. Source citations refer to immutable Q1277/Q1278 `native-document.rs.after`, SHA `46a030d74b0fedf0a0c10b7b87e9a1d1858fd75ad964f9a498bfdd1456a3b7f3`.

**Verdict:** 2 fixture defects, 0 smells, 0 nitpicks. No append-policy product defect established.

## D1, new append-positive input lies outside the preserved literal Style-header domain

The new suffix test explicitly puts `xmlns:w` on the appended Style's own extra_attributes (`native-document.rs.after:106345`). Its local expected suffix removes that declaration from the Style opening at line 106359. However, the unchanged append classifier scans actual conservative bytes before B1 compaction. The shipping caller passes `styles_xml` to `appended_styles_source_ranges` at line 34305 and applies the planned omissions only after classification at line 34337 or the append branch below it.

The existing literal scan rejects any direct `w:style` carrying a local `xmlns:w`, even one equal to the root binding (`native-document.rs.after:3166`). This is an explicit longstanding conservative domain restriction, not the B1 namespace omission predicate. A redundant local binding can qualify for full publication cleanup while remaining ineligible for the existing pure-append route. The approved feature does not authorize widening that route.

Actual `BODY2.stderr:34` records the first cached-case failure at source line 106372. Line 35 records observer counts `[1,0,1,0,0]`, extents `[432,656,432,586,0,0,4]` and invalid=false. Thus an append attempt actually declined with no suffix copy. The observer does not print the individual scanner return predicate. The local-w exclusion above is a source-derived sufficient conflict in the saved fixture, not a claim that this exact return statement was printed or separately instrumented.

Move the intended redundant declaration to a genuinely qualified property root in the newly appended style, retaining the existing literal Style-header append domain. Use the real typed/current property and source-owner premises, with independent exact property-range and suffix-byte expectations. Keep the old source prefix/tail literal, actual append/work/fit/copy assertions, final model proof, no-op/cache/reopen checks and both cache states. Do not alter the classifier, weaken the append assertion or substitute full-fallback success for this positive.

The first cached case stopped at the append premise. Its subsequent exact bytes, suffix/reference/final proof and lifecycle assertions are unvisited. The second uncached case is also unvisited. The flush itself returned before the assertion, but that does not qualify the intended append behavior.

## D2, the old literal-append fit reference now calls the compacting writer

`style_append_full_writer` at source line 67173 invokes public `document.styles.to_xml()` and then replays the source root. The newly implemented low-level to_xml intentionally compacts full-publication namespace declarations. Consequently this helper now returns a normalized full output, rather than the conservative full buffer used by the append classifier's bounded-fit proof.

The unchanged literal test uses that helper at line 67233, extracts its suffix and forms an expected result that retains the old original prefix/tail. It then compares `expected.len()` against this potentially shortened normalized full output at line 67244. That is not the deciding conservative buffer length supplied to the actual classifier, whose fit check uses serialized.len() at line 3265. Cleanup of declarations on old styles can make the test's normalized reference shorter while those old bytes must remain in a pure append.

Actual `BODY7.stderr:32` and line 33 record this fixture-length assertion failing before the observed flush. No append attempt, final model, later append, save or reopen assertions in this body were reached. This is not an executed classifier refusal or a reason to change its length domain.

Restore only this test's deciding initial full reference from the actual `full_publication_plan().conservative_xml()` bytes followed by the existing `retain_styles_root_attributes` routine. Derive the suffix, fit bound and corresponding model from that exact actual conservative reference. Keep the fit assertion and all byte/work/model/lifecycle assertions. The reference must precede observation/reset just as the old test does, without becoming Source authority or a new writer path.

Do not globally redefine `style_append_full_writer`. Existing full-fallback tests intentionally compare published normalized full output against it, including mutated-existing-style fallback at source line 67474 and unproved-source cases at line 67552. Their normalized semantics are independently useful. This finding supports the local deciding-reference correction, not unrelated helper or product changes.

## Preserved actual scope

All fifteen scheduled children actually waited with exact guards. LIB and seven catalogues passed without warnings. BODY1, BODY3, BODY4, BODY5 and BODY6 passed, while BODY2 and BODY7 failed as described. The actual Native artifact is `6ace5b40bf49f12bf652c9bc2185e9192bcd8b3b10c70908edb846295e90076d`, 217,503,480 bytes, Cargo fresh=false. No target was accessed by this review. Those bounded passing consumers remain real evidence and are not invalidated by the two fixture errors.

Neither corrected append fixture has run. No new RED/GREEN, full feature, mutation, scoped or final acceptance is inferred. Only this report was written. No source, compiler, product, target, Source-provider or stopped-work operation occurred.

END. Review-only lease released.
