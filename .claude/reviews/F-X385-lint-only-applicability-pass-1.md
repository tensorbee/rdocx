# F-X385 lint-only applicability pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Read the source13 HANDOVER first and independently authenticated all ten payload sizes and hashes against manifest `955d1a40bd4e13eecc2162e34e1ed4eb3adc1680db520d1dc13ccc89402d76a1`. Fixed comparison.rs is `6a205d338592bc14681ba70e64a4ac619fad47cad32e7067a2714dddd15129d3`. This assessment uses immutable before/fixed images, not later author code. It carries the unchanged production assessment in working microscope pass4 and addresses only six new test-syntax hunks.

At `crates/rdocx/src/comparison.rs:38938`, matches! evaluates the same layout/content tuple once and accepts exactly the prior table/control alternatives. The catch-all remains false. No fixture or asserted owner shape changes.

At `comparison.rs:40162` and `comparison.rs:40930`, role0 initialization moves into the Default struct literal. Both complete sequences still perform the actual role0 body read, set input_role to1, perform the actual role1 body read and then construct the identity context from those same two models, source operands, spans, bindings and documents. There is no skipped read, reordered capture or new default field value.

At `comparison.rs:40467` and `comparison.rs:40479`, the two publication arguments become immutable metadata borrows. The actual publish_run_source signature at `comparison.rs:25596` already accepts immutable metadata. All other publication operands, selections, source roles, actual result handling and subsequent equality assertions remain identical.

At `comparison.rs:41647`, the collapsed let-chain invokes field_source_run_fragments_at once in the same loop. Its fallible call still precedes coverage>1, which still precedes the same fragment iteration/UTF-8/drawing predicate. Short-circuit behavior and the resulting groups.push are identical. No source-model mismatch or group-count premise is waived.

The full before/fixed diff contains exactly these six hunks, all inside tests. Production bytes remain exact, including rooted-origin transport, complete-parent validation, graph/model/source gates and output custody. Actual Native12 new-unit and full R3 results, together with previously source-applicable old90/R4/F298 observations, remain applicable to the retained fixtures, arguments, predicates and assertions. A test replay solely for these lint transformations is not needed. This conclusion does not manufacture a new test execution or expand any historical observation's scope.

The earlier strict lint failure remains a failed epoch. New strict rdocx/binding and cheap format outcomes require their actual succeeding records. Installed Python, meaningful mutation execution, full integrated and final acceptance obligations remain pending. No compiler, runtime, target, source, scratch, plan or Git operation occurred during review. Only this report was written.
