# F-296, correctness, pass 4

**Reviewed**: `sprint/s99` working diff against `7b6144298819133ae0734b5a1c07eaa7539bb87d`. One stub file, two insertions and one deletion, SHA-256 `df5b296e82f6a7773d8a7792cad595b628e570389734c826e5fc21304dbaf536`.
**Reviewer**: Codex, independent review agent.
**Verdict**: PASS for the focused ordinary Python binding remediation. Zero defects, zero smells, zero nitpicks.

## Constructor and compatibility

- The installed PyO3 class constructor is `(author, timestamp, *, initials=None)`. Its Rust implementation uses `#[new]`. The stub now describes the arguments and returned instance on `__new__`. The public import, optional keyword-only argument and exact UTC normalization passed an independent runtime probe. I independently verified that strict mypy resolves both valid constructor forms to `CollaborationContext` and rejects a third positional argument. These match the approved Python binding. `crates/rdocx-py/src/document.rs:928`, `crates/rdocx-py/python/rdocx/__init__.py:108`, `crates/rdocx-py/python/rdocx/_rdocx.pyi:1069`, `.claude/plans/F-296-design.md:19`, `docs/hld/10-bindings-spec.md:1937`.
- The restored `@_final` on `Document` matches the pre-F-296 stub at `efa13928e^` and the installed runtime. Attempted subclassing produced the expected runtime TypeError. Strict mypy independently reported attempted inheritance from final class `Document`. The earlier installed stubtest errors about final and disjoint-base semantics are both absent from the corrected run. `crates/rdocx-py/python/rdocx/_rdocx.pyi:1078`, `/private/tmp/rdocx-s99-final.VTTDES/word-stubtest.log:43`, `/private/tmp/rdocx-s99-final.VTTDES/stub-remediation-stubtest.log:67`.

## Verification and remaining gates

- The corrected installed stub matched the repository stub byte for byte, SHA-256 `2041b112e7d1d3b9ece3f94c91c4d3d76429f452f9fcb000b60cb0ec361bcdd6`. The extension SHA-256 `f39d60cddfd6d36e71afd6318f4f4f28f13ec9bd581b200182116fbfd598f98d` matched the original failing run. All eight public-type mismatches disappeared with the stub change. Strict installed typing passed. The unfiltered debug run still reports ten private debug-only exports and their aggregate export-list error. Unfiltered release-wheel stubtest is pending. `/private/tmp/rdocx-s99-final.VTTDES/word-python-artifact.log:1`, `/private/tmp/rdocx-s99-final.VTTDES/word-stubtest.log:7`, `/private/tmp/rdocx-s99-final.VTTDES/stub-remediation-mypy.log:1`, `/private/tmp/rdocx-s99-final.VTTDES/stub-remediation-stubtest.log:1`, `crates/rdocx-py/src/lib.rs:142`.
- The live patch passed `git diff --check`. No untracked artifacts were observed before this review. This pass covers the ordinary binding correction only. A296-3 stays excluded, and the integrated verification and sprint review remain separate. `.claude/plans/F-296-design.md:45`, `.claude/plans/F-296-design.md:99`.
