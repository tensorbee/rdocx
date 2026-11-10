# F-X309, Native successor execution preflight, pass 1

Root independently read the complete actual controller `/private/tmp/rdocx-s961-f309-implementation-1/run-green-native.py`, SHA25621b3efba7acb6786854cab9e82fb7b4162ef388c5641f4d3644081cef3d17807. Its input manifest is9ce82faf08aac247b0661eb741eb4c4c2ee3088dca734b9e7fdc6fcdcb3a6f33 and frozen packet884f93bdc63f76b028aa603bece381578323e296335a582bfab23b8eee6ab05d. No controller, compiler, product import or test was executed by this review. The separate full candidate microscope is still in progress.

## Defects

### D1, declared formatter scope is enforced after mutation

The actual controller invokes `cargo fmt --all` at `/private/tmp/rdocx-s961-f309-implementation-1/run-green-native.py:37`. Only afterward does it compare changed inputs against the five owned Rust paths at`:40`. That detects an unowned formatting edit after it occurred and leaves the edit in place when the assertion stops. It does not implement the reported owner-restricted formatter action.

Use the actual pinned owner-only formatter with a verified no-child traversal mechanism, or format the owned files before a fresh source freeze and keep only the nonmutating workspace format check in this controller. Preserve this frozen controller and input receipt. Re-review the affected transport delta before a runtime lease. No product defect or failed test result is inferred.

## Smells

None found in the remaining bounded transport scope.

## Nitpicks

None found.

## Other reviewed transport and debt

The controller authenticates the declared source/configuration and original three retained inputs. It rejects effective compiler/profile overrides, records real child exits and guards, requires fresh output, identifies the actual emitted lib and existing integration executables, retains their bytes without pretending execution relocated, checks exact unique collection and result membership, and stops before later phases on any failure. The proposed batch is ten Native cases and one existing container integration case, followed by affected all-target/all-feature checks and strict Native Clippy. No Python, CLI, wheel, timing, RSS or final union qualification is dispatched. No further concrete transport finding was identified in this pass. All successor outcomes remain unexecuted and D1 blocks this execution packet until corrected.
