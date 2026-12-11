# F-X358 mixed ordinary source and runtime review, pass 1

## Verdict and scope

0 defects, 0 smells, 0 nitpicks in this bounded mixed-run milestone. The inspected correspondence repair preserves the actual typed/raw distinction and the retained evidence supports its stated mixed import, text, edit, write and reopen observations.

This is an independent review by an agent that authored neither source nor evidence. It does not approve the draft design, complete B1-B4 or grant provider completion. Native editing/migration, move/split/source remaps, nested geometry, defaults, complete imported/source/comparator/cost qualification, Field lifecycle and final acceptance remain pending. Their absence is not an artificial defect in this bounded pass.

## Source assessment

Read CHECKPOINT.md first, then the full Q361-to-fixed-v3 diff, affected retained source contexts, common tests, observer correction and raw evidence. Source citations below refer to `.claude/scratch/F-X358-ordinary-b1-mixed-20261120/fixed-v3-source/crates/rdocx-oxml/src/text.rs`.

Q362 changes only complex_field_events correspondence in production. At `text.rs:14021`, it examines retained raw-child root headers, skips encoded outer-root attributes and records qualified Word Ruby slots at their existing modeled-child positions. Qualification uses each retained root's local namespace declarations together with the enclosing run context. A foreign local name does not become Word Ruby. The actual Ruby payload is not reparsed to reconstruct another model.

At `text.rs:14058`, the original source walk consumes retained raw Ruby positions in encounter order at the current modeled-child boundary. A source Ruby becomes a typed result only when nonempty, not the retained raw owner at that boundary, and paired with the already parsed current Ruby content item. Thus an earlier opaque or empty qualified Ruby does not consume a later typed Ruby slot. Existing boundary accumulation, original raw/source-range pairing, final typed-cardinality refusal and Field event construction remain in place.

This changes correspondence, not parser admission. Typed recognition and opaque fallback remain decisions of the actual run/Ruby parser. No new model field, public API, replay permission, Source authority or physical-owner inventory is introduced. Q361 ruby.rs/document.rs remain exact, so the disposal/COW implementation is not replaced by an older file.

The opaque control at `text.rs:31963` exercises locally declared q:Word owners with unsupported producer attributes before, between and after typed owners, plus empty qualified and locally foreign owners. Its assertions require the same accepted base text, exactly two typed Ruby items and three retained HIDDEN owners through serialization, followed by unchanged text and typed count after reopen. The common and edit tests additionally cover one physical outer run, outer bold, positioned foreign raw content, two natural Ruby owners, annotation exclusion, held-clone independence and actual base editing.

## Q363 observer and reimport correction

The retained observation-body.stderr contains the actual serialized fragment starting `<w:p><w:r x:producer="outer" xmlns:x="urn:producer">`, followed by the expected Ruby structure and foreign marker. The original isolated NsReader observer lacked the enclosing Word namespace and therefore did not recognize the qualified Word run. It was not evidence of producer-attribute loss.

The final common observer at `text.rs:32015` supplies that enclosing Word context. Its original producer value/count, qualified Ruby-to-run parent, required direct-child sequence, exact raw marker and accepted/Run text assertions remain. The extra scope changes observer depth and adds a qualified paragraph-parent assertion. The subsequent standalone reimport supplies the same Word declaration on the fragment root. The retained common-v2 MissingElement failure is consistent with the previous context-free standalone import. No production serializer or importer namespace rule was relaxed for these corrections.

The common-v3 body and fixture are byte-identical on canonical Base and fixed source, with no new variant/accessor reference required by Base. Its first assertion independently requires LBASEMALTR. The final Base actually reaches that assertion with LMR, making this genuine semantic RED rather than a missing-method, parser-setup or observer failure.

## Evidence authentication

Fresh hashing reproduces CHECKPOINT digest `5c4b38f8b0ad6d4b9dcf1b6f14547c51953bbdb85006a507dc4f56cd27c4f050` and B1 manifest digest `59e5b8e02b563ca7d415a5fb2d563ff039124023ec27946fa50c9728541dd531`. All166packet entries and all42original plus65Q361 manifest entries match. The full recomputed Q361-to-fixed-v3 diff matches its retained diff exactly.

Final/live text.rs hashes to `b27c2fe9c47857977fa9446a45290d8460755299e8b4544e2ab845093f042d33`. Final/live Ruby and document hashes match their Q361 snapshots. The common body occurs exactly once in each final Base/fixed snapshot and reproduces `b7545027fbe92d15da72894d59ffdf33d011ebe86e14ca295067f4e89c97ba09`.

Both final Cargo streams end build-finished success=true, contain no compiler-message diagnostics and include their recorded fresh=false selected artifact rows. Retained Base executable hash is `3da77459629866e69ad7ec17afae781d8fc9d3e9c9d77ae79787708bba18b396`. Retained fixed and current selected target executable hashes both equal `97784d0659e2dfb761b6612af846090b68a7ea37baae91cfc54c2688e132e3d3`.

Actual Base discovery contains1353tests and one exact common selector. Its raw body reports0passed/1failed/0ignored and the LMR versus LBASEMALTR assertion. Actual fixed discovery contains1361tests and each of the seven requested selectors exactly once. All seven raw fixed bodies report1passed/0failed/0ignored with empty stderr and recorded exit0. The four existing complex-field controls are relevant to the modified production event correspondence. Discovery is not a whole-suite run.

Earlier source generations, parser-cardinality failure, observer count failures, diagnostic serialized XML and standalone-reimport failure remain present and authenticated. They retain their distinct meanings. The final common-v3 result does not erase them or reinterpret an earlier setup failure as the original semantic RED. Prior Q361 eight-body evidence remains unchanged, without claiming a new disposal run in this milestone.

## Counts and handback

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

Only read-only source, log, diff and hash inspection plus this report write occurred. No compiler, candidate execution, tests, old helper execution, process probes, remote calls, Git mutation, source/plan/shared-record edit or held-worktree access occurred. Review ends here without remediation or execution authorization.
