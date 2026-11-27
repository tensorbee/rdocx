# F-X359 baseline compile, independent pass 1

Verdict: 1 test-source defect, 0 smells and 0 nitpicks. Q1144 is an actual compile blocker. There is no semantic RED and no product failure classification.

## Authenticated actual epoch

The native1 result MANIFEST.json is a direct path-to-record map. Independently authenticated all 14 payloads, SHA-256 `d91c9838c752c11c9775cd36a3881a5fe54f240a53be7e6e7ccb5ec3676123dc`. All 234 source/build/contract records, comprising the approved 221 plus 13 rosters, independently match current files. SOURCE-PRE, SOURCE-POST and LIB PRE/POST are exact, including membership, configuration and null artifact state. The one direct LIB receipt records started, waited and exit 101. Both raw streams independently join their recorded sizes and hashes.

The locked, offline, two-job library compilation ended at 2026-11-27T17:17:30.016993+00:00. RESULTS.json records one of nine planned children and the compile-stop assertion. UNVISITED.json explicitly contains all four catalogues and all four bodies. No test artifact, fixture admission, first-public premise, repeat outcome or control result is qualified by this epoch. Q1143's corrected success-output branch was not exercised and is not runtime GREEN.

## D1, Q1144: snapshot collection retains borrowed bookmark text

`crates/rdocx/src/field.rs:25347` declares snapshot bookmarks as `Vec<(Option<i32>, Option<String>, String)>`. The mapping at line 25396 supplies `bookmark.text()`, whose actual iterator element is a borrowed `&str`. The collection at line 25399 therefore cannot construct the declared owned vector.

Actual `LIB.stdout:235` contains the sole compiler-message error, E0277, with that exact expected String versus actual &str diagnostic and those source spans. LIB.stderr ends with the matching one-error compilation refusal. This is a genuine new test-source type error, rather than unavailable private API RED, a failing runtime assertion or a product algorithm defect.

Recommend the bounded ownership conversion `bookmark.text().to_owned()` at line 25396. Preserve the owned snapshot type: these snapshots intentionally survive later document mutation, save/reopen and repeated comparisons. Do not change predicate values, fixture content, public behavior or snapshot equality to accommodate the compiler. This one conversion preserves the actual text value and supplies the required ownership.

Earlier source reviews qualified the donor provenance and predicate intent without compilation. This actual compile now establishes the missed ownership mismatch. Preserve those historical reports and this failed epoch rather than relabeling any of them as compiled evidence.

## Required successor boundary

After ordinary remediation and independent affected source/controller-rebind review, the approved nine-command baseline still needs a fresh actual LIB result, four positive exact catalogues and four actual bodies on the corrected source. Reuse of this story's own warmed target requires the explicit origin/configuration/artifact checks and a fresh result directory. This failed run supplies no successful executable for fallback and discharges no semantic, microscope, mutation or final gate.

END. Only this assigned report was written and prose-checked. No source, test, plan, scratch, status, progress or Git mutation, target query, native/Cargo/helper execution, rerun or remediation occurred. Worker report lease released to INT.
