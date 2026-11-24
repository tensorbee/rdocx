# F-X358 Q464 to Q489 strict remediation contract pass 1

Independent contract assessment. Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and provenance

I did not author Field's grouping/remediation proposal. I authored portions of the earlier projection implementation and adjacent F358 work. Those are frozen comparison inputs here and are not independently reapproved by this pass. This assessment addresses only the new strict-diagnostic repair contract, its actual callers, proposed types and preservation obligations.

Read HND first, then complete CENSUS, DISPOSITION, CALL-SITES, PINS and SOURCE-CENSUS-PINS. The fresh output path was absent and untracked. The six-member manifest SHA-256 is e7385ae67307ad85b379812ed0aeff48bdfbfd9c2a2dc20674d82b60e4909b51. Root confirmed the task's prefixed6 was the member count, not a different manifest hash. All six members and eleven PINS references authenticate. Sole F358 plan SHA-256 is b2518d571143582e92689db86413a88e9ace878fb6b5156848482522fa8095aa.

All191 listed Rust sources authenticate from their exact retained or canonical read paths, without cfg/feature/test filtering. I independently checked all literal occurrences of the seven affected function names across that roster against CALL-SITES, including definitions and test adapters. The seven proposed type names have no collision there. Actual saved strict diagnostics contain26 unique sites and50 emissions, matching the disposition table. No compiler or test was invoked.

## Assessment

The three aliases name existing tuple representations and preserve real output and argument lifetimes. RubySourceSnapshot ties its output only to self, with expected Weak independently borrowed. FieldRecipeSources retains independent work, maps and mutable error-slot borrows. ComplexFieldEvents keeps the existing tuple order and both actual caller Result conversions, including the deliberate parse-error-to-None qualification. No alias introduces allocation, authority, new generic policy or a forwarding function. See .claude/scratch/F-X358-q464-q489-strict-remediation-contract-20261121/CENSUS.md:7, :25 and :44.

The four two-operand records are cohesive at their actual substantive cores. FieldSpanReadFacts retains both independent optional destinations, the old evaluation order and relocation argument. FieldOutputMapping keeps map presence independent of preservation policy. PatchedValueEvent retains the actual borrowed event and physical Start/Empty form, without moving any effectful argument expression. TypedCachePayload holds the actual runs and comment ranges without capturing work or rewrite state. All four signatures reduce to seven arguments, require no heap storage or Drop behavior, and have complete actual caller adaptations. Entry destructuring permits the same original bindings and bodies. See CENSUS.md:63, :82, :86, :109, :111 and :132. Actual compilation and borrow compatibility remain future checks, rather than an implementation prerequisite to assessing these concrete signatures.

The nineteen mechanical dispositions preserve the actual short-circuit predicates, current-owner inspection and deferred error locations. In particular the Q466/Q467 chain writes bytes first, then executes map.extend even with a previously stored map_error, and only then checks whether the new error may be stored. It does not accidentally suppress map advancement or turn metadata failure into immediate I/O failure. See DISPOSITION.md:38 and the frozen prepared/text.rs:5743 through :5750.

The slot flattening obtains the same fixed array once and lazily yields present mutable ranges in begin/end/first-start/first-properties/last-end order. Keeping the inner update body preserves partial updates and start-before-end overflow behavior. The from_ref changes retain the same synchronous range argument and the callee's genuine internal ranges.to_vec, resource checks and Result. No heap-allocation saving is claimed. See DISPOSITION.md:55 through :59, frozen prepared/text.rs:27565 and :27719, and the pinned lower document.rs:1141 through :1155.

The final-use Option moves do not consume their referenced state early, and the matches/contains spellings preserve the same alternatives and equality. No behavior change, suppression, blind fix or widened source scope is selected. Existing semantic assertions, observer rows and inputs remain protected. The packet accurately distinguishes applicable existing controls from executed discrimination of every rare map-error combination. See DISPOSITION.md:9 through :36 and :61 through :86.

## Disposition

Defects: 0. Smells: 0. Nitpicks: 0. No blocking contradiction identified in this finite proposed repair contract. Exact source preparation, independent source assessment, actual ordinary/strict feedback and selected finite bodies remain required. All26 registered diagnostics remain unresolved until repaired source and actual strict success. No prior projection implementation, Source/funding, B1 to B4, provider, formal or final gate is approved by this pass. Only this report was written. End of pass.
