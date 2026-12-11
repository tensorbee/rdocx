# F-X387, Q1653/Q1654 caller repair, pass 1

Result: 0 defects, 0 smells, 0 nitpicks. Independent bounded assessment of Root's compiler-caller repair, not a full working review or runtime qualification.

## Scope and authentication

Root authored this change. I authored neither these three caller repairs nor the underlying nested-boundary implementation. Authenticated all10 members of MANIFESTac8a531ce5e31d41424fa48b64115354f996e08b1ffb855da05eeb8710ba180e and all47 members of actual nested-runtime1 EXECUTION-MANIFEST703c0f5ab38611cac9dc86e59ce5df35ad803345697d600d01347fba8282e8cb. Actual worker7109/source355/configuration30 after guards match. The packet's current progress and existing worker identity remain bound.

Full afterimage bbe1a52de616ec2c37ace011ff3e21181b0e9475d781b89642a46f50127fe9da reconstructs from beforeimage60e845ec with exactly the declared substitutions. Independently generated full reverse diff equals INVERSE.diff byte-for-byte. No fixture string, expected result/assertion, field argument, allocation path, Source policy or nested-boundary algorithm changes.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Caller and cfg assessment

At packet `comparison.AFTER.rs:56557-56559`, the w/q fixture loop supplies its fixed declared Word namespace as xmlns:w or xmlns:q. The fragments already use exactly that loop variable on run, property, instruction and field-marker names. NamespaceBindings is the existing Vec of String pairs at30, and actual_field_source_fragment34821 strips xmlns: from those exact keys before namespace closure. This is the correct caller operand for the existing field grammar, not a spelling-based fallback inside the parser.

The two calls at56580 and56587 retain the exact field/uncached strings and unchanged expected split tuples, now passing field_scope as argument2 and the old None projection as argument3. No new expectation is learned from output.

At77467-77469, the captured-owner caller passes occurrence.scope with occurrence.source. The same actual occurrence was just qualified against role, story, owner path, field slot and the actual parent bounds at77449-77465. It does not substitute a default or another owner's scope. Existing prepared result-owner, run/control counts, ordered result, text and later assertions remain unchanged.

At16013-16025, cfg(test) is added only to guard_source_body. The complete private wrapper body remains unchanged. Its21 call expressions are all within the existing cfg(test) tests module starting41183, at42036 through59009. The22 textual occurrences comprise its definition plus those21 calls. The substantive production guard_source_body_at16028 and its complete function body are exact to the beforeimage. No production boundary is disabled, redirected or replaced by a compatibility shim.

## Actual failed predecessor and limits

`F-X387-Q1632-nested-runtime1-20261130/EXECUTION-HANDOVER.md:7-11` records three actual children ending versions0/0 then CHECK101. Three E0061 callsites lacked the new scope operand, and the unused test wrapper produced dead_code. No fresh LIB, catalogue or body was reached. Those are compiler frontiers, not semantic RED or nested-field acceptance.

Author-recorded standalone rustfmt0 is retained as static preparation evidence. New compilation, five selected bodies and every pending nested/opaque/work/Source/LOCAL gate require a separate actual grant and source-bound results. Prior functional/source assessment remains applicable only across this exact minimal delta. No source/progress/helper changes, compiler, runtime, formatter or target action occurred. Only this review was written.

END
