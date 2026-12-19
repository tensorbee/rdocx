# F-X428, all aspects, pass 1

**Reviewed**: Working tree on work/f-x428-codex at Base 83ae42c41, four files, 311 insertions and two deletions. Worker recorded the approved plan at 1547372d7 and final diff SHA 664927f7e1547ad639d956c94a8aac66c3c998fd1e8d0a8abf65f06414007d0e. Independent Codex orchestration review of implementation by the catalogue worker.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

- Correctness. `crates/rdocx-layout/src/style_resolver.rs:1147` gives ordinary Counting distinct positional digits at zero and from 100 onward. Thousand groups once at the myriad boundary, uses U+3007 for skipped places, elides the initial one at 10 to 19 and returns an empty numeral above 999,999. The native edge probes distinguish zero glyphs, both group boundaries, blank output and the surviving fixed template. Numbering state and existing legal overrides are unchanged.
- Contract. The new formats enter the existing marker visibility predicate and shared formatter. The same formatting policy feeds current/ancestor numbering context and direct note labels. The facade tests compare positioned marker text and numbered outlines before and after ordinary reopen, and distinguish both attached and note-body automatic markers from custom stars. No broad support for unrelated numbering formats is claimed.
- Panics. The positional digit lookup indexes only decimal ASCII bytes produced by unsigned decimal formatting. The group conversion uses six fixed nonzero divisors. No unchecked arithmetic on caller-controlled text or new recursive traversal.
- OOXML. Existing typed numbering enum and schema persistence remain in place. There is no parser or serializer change. The signed native list boundaries and note captures are independently pinned to generated schema-valid sources. The implementation tests exercise the actual facade and authored numbering model.
- Tests. The four named scoped cases exercised the intended semantic RED at the claimed Base and GREEN at the candidate. Correcting the observer to read multilingual positioned text changed no product behavior. Existing unsupported formats, restart and legal numbering controls passed, as did affected-crate Clippy. The final same-source native and deterministic comparisons are explicitly pending.
- Structure. Single existing formatter owns the added policy at `crates/rdocx-layout/src/style_resolver.rs:1182`. New tests use existing carriers and the existing page text collector. No public API, dependency, file or crate is added.
- Hygiene. The initial worker diff has four feature-local tracked changes. Worker progress, named command logs and native evidence remain needed for integration. Both new public tests form source packages in memory and write no temporary inputs.
