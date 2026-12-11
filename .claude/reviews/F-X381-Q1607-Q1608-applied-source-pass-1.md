# F-X381 Q1607/Q1608 applied source pass 1

Verdict: 0 defects, 0 smells, 0 nitpicks. Review END.

Independent narrow test-only assessment of the two Source3 corrections. No full bank re-review or runtime qualification is claimed. Authenticated all14 payloads of `.claude/scratch/F-X381-Q1607-Q1608-source3-20261130/MANIFEST.json`, SHA-256 `df8e6e65b07ff9a35360f9a1ad232ce296eedfc20904ed5b698142069e47c268`, and its HND55617a1a. The complete beforeimage is exact Source2. Independently reconstructed both full unified diffs, and the applied afterimage matches the worker source355/config30 guards. Python remains exact Source2.

The entire change is visible in APPLY.diff. Immutable document.after.rs:62409 removes only the unused source mutability qualifier. The same fixture, validation, selected fragment and host calls remain in order. No expected graph, input or control changes.

At document.after.rs:62597, the same SHA256 digest is evaluated once over the same actual package member. Each of its32 bytes is formatted with lowercase two-digit zero-padded hexadecimal, in digest order, and collected into one String. This yields deterministic64-character lowercase output including leading zero bytes. The surrounding F381_SHARED_INPUT label/role/member/sha256 field schema and member iteration are unchanged. It replaces unsupported whole-array LowerHex, without changing what is hashed or adding an oracle derived from output.

The new owned feature fragment removes exactly once from the complete afterimage. The result is byte-exact the Source2 feature removal and pristine document SHA-256 `a166573a7d84cc941e104134be06debcff119e40824405c992c676090c5fe9c3`. Thus production and old test bytes are unchanged. The exact inverse recovers every Source2 byte. All fixtures, schema, roles, expected graphs and51-subcase bank remain otherwise exact. The Python file and its8-cell bank are unchanged, not newly executed.

Actual prior CHECK101 remains preserved. It ran no LIB, catalogue, body or semantic subcase, so no RED or Q1603 outcome follows. Standalone author rustfmt0 is static evidence only. This review ran no compiler, formatter, helper, Native or Python code, and changed only this report. Ready for Root's separate affected check/runtime grant. All original implementation, LOCAL and final obligations remain pending.
