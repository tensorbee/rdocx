# F-X397, Q952 restored root, pass 1

**Reviewed**: Actual postcheck packet F-X397-q951-postcheck-diagnostic-runtime1-20261125 in the active F397 worker, all20 ordinary members, manifest SHA256 `9031e9bdd4ed1c61954147c5bb5150aef40c37d7346a71b197135542feef1661`, against exact applied84b1 source and its functional f7a1 predecessor. This is an independent actual-comparand/source-cause assessment, not a repair or full microscope.

**Verdict**: 1 defect, 0 smells, 1 nitpick. D1 continues adopted Q952. N1 is a documentary raw-line locator, not another product defect.

## D1, restored root QName dependencies are filtered out and not validated before emission

`crates/rdocx/src/document.rs:5053-5059`, `:4272-4285` and `:5729`.

The actual replay output is642bytes, with retained `<q:hyperlink z:id='new' x:lex='A&amp;B'>` and a matching q closing name, but no literal xmlns:q anywhere. Actual `BODY.stderr:7` prints that borrowed buffer. Its integer-array decoding independently equals actual-replayed-query.xml SHA256 `46da3f062f6fbd5aed99d9c8612dea9fdb1172772455b0ed27af540d56bd0ece`. Lines8-10 return None for all three scanned owner candidates. The actual p range377..620 has w/r/mc/wp/z/x scope but no q. Line11 has actual={} and actual_count0 versus expected_count1. This is an observed missing qualified root/key, not a wrong new relationship value or raw alias-key inequality.

The source explains the missing root closure. Ordinary namespace-owner filtering derives required declarations from NamespaceMarker facts. `element_declared_prefixes` at `document.rs:3836-3889` deliberately excludes a modeled Word use from those facts. The qualified q hyperlink therefore does not demand q through the ordinary marker policy. `namespace_owners_from_spans:5053-5059` drops declarations without such a marker use, before adding typed_hyperlinks at `:5142-5163`. Actual fallback-owner diagnostics consequently contain z/x declarations but omit q. This ordinary modeled-prefix optimization cannot by itself supply dependencies for a newly replayed lexical alias root.

The retained shell still has its exact q opening and original parent_bindings at `document.rs:4335-4340`. During restored-opening assessment, finite_hyperlink_shell first validates the CURRENT candidate's root and attributes. At `:4272-4285` it then resets bindings and reads the retained header only to apply its declarations for CURRENT CHILDREN. It never validates that retained header's own q name or complete attributes under the planned restored parent. Equal current/restored child-meaning vectors therefore do not prove the replacement root is qualified. The emitter at `:5729` copies retained.opening directly. The q declaration is absent from both that header and the selected parent output, yielding the actual unbound restored root.

This is one shared root-custody defect across declaration planning, prospective validation and output. It does not justify weakening finite_hyperlink_shell, postcheck root selection, unknown-attribute custody or general namespace matching. The actual new relationship value survived into the output, and the opaque old-ID bytes remain. Neither fact closes the root namespace obligation.

### Required bounded correction

After the original complete source/current association is earned, derive the exact restored root's QName and all root-attribute dependencies from the retained source header plus its actual retained parent bindings. Preserve explicit local declarations and shadows. Add only those proven necessary bindings to the selected owner's coherent declaration target, or refuse a genuine conflict. Do not merge all source scopes globally, infer q from spelling or extend ordinary marker eligibility to every modeled Word prefix.

Validate the complete restored root and ALL attributes under the actual planned parent plus its own header declarations, including duplicate names and the known/unknown attribute key policy. Then verify current children under that same actual replacement scope. Recompute the effective candidate peer/source uniqueness and conflict/overlap checks after the earned declaration requirements are incorporated. A declaration target and shell replacement at the same event must form one coherent plan, not independent replacements. Preserve exact Source/Publication and private-mask keys, actual new-ID retention and the opaque same-ID inventory.

A root-aware helper or dependency record is prospective implementation, not credited by this report. Require actual qualified emitted root and complete key reconstruction in the same primitive, plus affected Native no-op/edit paths, ambiguity/shadow/root-attribute controls and all final graph gates. No unresolved-QName waiver or postcheck suppression is acceptable.

## Actual runtime and qualification limits

Authenticated all20 members and exact source8 pre/post maps. Fresh LIB and exact positive catalogue exit0. The sole primitive exits101 after replay reaches the postcheck. Independently joined the real logged output and the actual None/count records. The observed postcheck clause is exact, while the filtering/validation/emission chain above is source-supported cause attribution. No claim is made that a particular earlier branch was directly instrumented.

The Native six saves were not replayed in this diagnostic epoch. Their exact internal clauses remain unobserved. Earlier paired writer images are a different earlier stage/epoch, not this final642-byte query. No successful Native publication, comparison, ZIP output, original alias18 completion, lifecycle, mutants or scoped/full acceptance is credited. Original seals remain immutable.

## Smells

None found.

## Nitpicks

### N1, HANDOVER points to the wrong raw input line

Active F397 `.claude/scratch/F-X397-q951-postcheck-diagnostic-runtime1-20261125/HANDOVER.md:5` says the borrowed final XML is BODY.stderr line3. Actual line3 is F397_FALLBACK_OWNER. The postcheck input is line7, followed by candidates8-10 and refusal11. The output bytes/hash and other locators are correct. Preserve the existing seal and add a forward documentary erratum for this locator rather than rewriting historical evidence.

Only this canonical review file was written. No source, plan, progress or status changed. No Cargo, runtime execution, target, executable, controller or held/retired path was accessed. Return to INT for Q952 normal disposition and the forward locator correction. Review ended.
