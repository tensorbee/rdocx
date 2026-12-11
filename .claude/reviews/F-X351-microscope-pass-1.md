# F-X351, full implementation microscope, pass 1

**Reviewer**: Codex contract_334, independent of the F351 implementation author. I contributed no F351 source, tests or design mechanism. I authored the earlier F370 writer repair. Its already integrated, unchanged writer is an inherited boundary here, not a new self-review or F370 acceptance claim. The prior independent F370 review remains applicable.

**Reviewed**: The full working difference of `work/f-x351-codex` against `3d05591592b4b1cd7bd92de7fe0a3497446fcbf6`, four files, 1604 insertions and 6 deletions. This includes the approved plan acknowledgment, html.rs production and tests, the existing regression entrypoint and the two listed HLD10 paragraphs. Canonical HEAD was `ebaa730eedd0889d8b811a869187d3f61e70659c` and clean before this report.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. This closes this independent local implementation review. It does not approve final integrated acceptance or a new LOCAL dependency exception.

## Defects

0 defects found.

## Smells

0 smells found.

## Nitpicks

0 nitpicks found.

## Identity and evidence

Authenticated `/private/tmp/s961-f351-micro-input1/INPUTS.json`, SHA256 `295c0ad2a33f40ab0a6f14da5ecc915056c29db63181a2d9f9d400ef3dd216d0`. All 16 canonical document pins, both 358-input source catalogs and the 5051-file worker catalog matched. They still matched at the final read guard. The approved canonical plan is `10d54c3e6adb7ff35825beef11fc489dca41e3d9fef7eec960a4c29b56c56631`. Read the canonical workflow, microscope command and generated adapter, approved contract and cited spec, independent contract reports, provider boundaries and preserved story evidence.

Actual final html.rs is `9f18b607b000cc471e96a334771c23c8c8be7fe3a94a6ea94995f92721bde7fe`, regression_test.rs `4abb657d14b8e16503ec2587dd0534a979cf85ae93ffb26a4d9bd10715f1433c`, HLD10 `6f11e1295be01efcb8997ee438ebb9a0133c5f6ae7a4c0796d421567a2d31406`, unchanged writer `9cbd2e4ee8f7e07fbbd0911783c7c339bdee6012eeb23138a69e7ac2407f164d`.

Authenticated every member of Base414, fixed401, remaining-readiness7, remaining1/2/3/4 packets412/392/392/412, mutants1132 and formatted505. The latter two manifest hashes are `bd67ff72f889050de82e1952c89a5d8ee4b47a834cf4654b595239292901468c` and `cac359ae37e3c81e62585973fceb56cd404265c6f46a1f92fbe5a0664d66d61a`. Receipt, executable, source and assertion applicability were inspected separately from aggregate counts. No test, Cargo command or executable was run in this audit.

## Six aspects and contract closure

| Aspect | Result and inspected boundary |
| --- | --- |
| Correctness | 0 findings. `crates/rdocx/src/html.rs:635` retains original input/event/depth/text guards before context conversion. At :717 the exact InlineHtml text, actual Heading/TableCell ancestry and image exclusion jointly gate HardBreak. Matching End events retire context. Conversion preserves source ranges and adds no parser container, opening-stack change or source-element entry. |
| Contract | 0 findings. The four public routes at html.rs:1026, :1034, :1039 and :1095 still converge on the existing projection/import path. No extra raw spelling, body/list paragraph, chart title, block HTML, image-alt, code or escaped-text admission appears. Existing options, template and image semantics remain. HLD10:2229 and :5350 describe the same bounded behavior and original priority. |
| Panics | 0 findings. New production context increments/decrements are checked and use existing errors after the original guards. Successfully checked global depth and the balanced parser events bound this narrower context. New unwrap/index premises are test-only, with admitted parser/model topology established before their desired assertions. No new untrusted slice, recursive parser, allocator promise or unchecked production arithmetic was introduced. |
| OOXML | 0 findings. Production changes no OOXML writer, schema placement, namespaces or opaque XML ownership. Existing native Line-break publication is exercised through actual import, package save/reopen and reexport. Source document/template byte preservation is asserted. |
| Tests | 0 findings. Tests independently pin original parser events, byte ranges, typed breaks, full LF text and adjacent character marks/targets, real DOM/publication limits, resource errors, file/image routes and current Native producer inputs. The accepted and rejected controls discriminate the actual changed predicate and cut ordering. Local and final evidence remain distinct. |
| Structure | 0 findings. Shipping changes stay in the existing bounded event loop. There is no new module, file, public API, trait, generic, feature, dependency, Source authority or quota. The visit trace at html.rs:624 is cfg(test) and records actual entered original events after their original charge, without becoming production policy. |

A1 and A2 are covered locally by Native heading/cell 0/1/many inputs at `crates/rdocx/tests/regression_test.rs:424203`, normalized source kinds/code at :424297, real chart table/title ownership at :424462, and completed emphasis/link lifecycle assertions at `crates/rdocx/src/html.rs:7222`. Current writer spelling and owner admission precede import assertions. Full paragraph/cell text includes whitespace. Break runs do not acquire an invented formatting promise. Page/code normalization and the ordinary chart-title exclusion remain explicit.

A3 and A4 are challenged by html.rs:6973 and :7374: exact rejected spellings, escaped/code/body/block/image-alt controls, context exit, multibyte source ranges, original diagnostic messages and actual link/image mapping. A break creates no phantom source mapping. The file/resource tests at :7798 use genuine PNG, invalid PNG, unsafe path and UTF8 errors, all four APIs, options/default/template paths and held template state. Cleanup removes exact owned files followed by nonrecursive directory removal.

A5 is challenged separately at html.rs:7447 and :7572 and regression_test.rs:424639. Independent near/at/over fixtures cover original input/events/text/depth, generated HTML, actual DOM and publication runs/blocks/table dimensions, and the public combined diagnostic boundary. The independently padded input accounts for the shared input/output byte field. Actual default-limit image plus raw diagnostics proves combined refusal, and the 100001-event input preserves original-event error priority before invalid image work. These tests do not infer unpublished ledger amounts or parser-internal preprocessing bounds.

BRP1-BRP6 at html.rs:7050 and :7156 establish actual iterator entry, cumulative original raw charges, the current failing event and no requested suffix. An eligible buffered break remains nondiagnostic while an unmatched opener is unresolved. Uppercase/attribute/image-alt definite drops still win where the existing priority requires them. Completed-pair controls preserve typed content and marks. No full-input parser inventory is credited as evidence of consumer early exit.

A6 local Native paths and A7 local current-producer/reopen/reexport observations are fulfilled at their declared local boundary. A8 and the external portions of A6/A7 remain final. The old whitespace-blind judges do not supply break-aware reader agreement. The original F344 policy, source charging, container retirement, buffers, image bookkeeping and atomicity are preserved rather than reimplemented. No promised final row has disappeared.

## Mutation and formatting applicability

Inspected all fourteen valid compiled variants across thirteen mechanism families, including distinct M12P and M12D. Each credited observation has compiler0, positive named membership, actual semantic assertion101 and exact source restoration. The original M03 controller's lost wait remains unknown and uncredited. The separate verified M03 retry supplies the uppercase discriminator. Setup failures and earlier surviving observations remain retained rather than relabeled kills.

M13's actual recipe changes only already buffered HardBreak whose original source slice is exactly `<br>` at a real original-event cut. Its BRP assertion fails with diagnostic-limit instead of retained-text error. On that same mutant the completed-pair and noneligible-cut controls pass. This is distinct from disabling conversion, suppressing all diagnostics, or altering the failing event. M01-M12 separately challenge admission, heading/cell contexts, image exclusion, retirement, SoftBreak, original charges and source/diagnostic mapping. All final source restorations and rebuilt shipping observations are authenticated.

The local union comprises twelve current functions plus six explicitly source-applicable earlier observations, not eighteen fresh runs. Final formatted-source evidence is nine fresh shipping functions, a build, two positive listings and six strict checks, all eighteen guarded waits with exit0 and matching source guards. The six formatter/parser utility waits are separately recorded. Opt-level1 and pinned Rust1.97.1, locked/offline/jobs2, stack8388608 describe semantic checks, not timing, RSS or final Native acceptance.

Read the complete 559-line formatter diff. It changes layout only and preserves the actual assertions and fixtures. Archived before/after files match pinned rustfmt stdout, its second application is identical, and the ordered Literal token evidence preserves 2702 html and 392376 regression literals. This is formatter-only applicability plus literal preservation, not an AST equivalence proof. Historical mutation executions remain attributed to their historical source. Initial guard failures9/10 and unavailable first formatter PID facts are retained honestly. Current formatter/parser receipts, formatted build, all nine shipping assertions and strict fmt/check/clippy/prose/adapters/diff are actual later evidence.

The canonical compilation census additionally contains the F372 integration-test-only fifty literal correction. It is outside the worker lib/regression build. No worker observation here is called a new execution against the whole canonical source tree.

## Limits and handback

Both pinned break-aware external readers, all fourteen generators, full original/import-reexport Native union, installed Python/CLI/bindings, seven samples, literal hash49 check, Word/schema/Source/WASM, CI, three-host SemVer, F286/resource measurements, full integrated verification, sprint review and delivery remain pending as required. No sample or baseline was changed. No new downstream LOCAL provider exception is selected for F351, and this report does not mark the story done.

Only this report was written. No source, test, plan, HLD, status, progress, target, evidence packet, process or commit changed. This audit ends and canonical report ownership returns to INT.
