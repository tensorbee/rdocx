# F-X408, Q3974 ordinary section reference order, affected pass 3

Verdict: 0 defects, 0 smells, 0 nitpicks.
Manifest: 764b8dc1c4df3422bccaa56b3285cd7083eb0334cdf626fde9269e0dd23dd843.
Combined: f355f229244e171fde0e86eccd83eb8bdf7d880952ff6cf73480252eac65b3d8.
Base: fa45b749d0f4130f428359d9cf4381052e953b14.
Predecessor-review: 1c55d3c3d0a7ba8d0f2d8700019cd5092f8d29400cb3e13340e4fa0ebea6896d.

Only the Native `document.rs` candidate image differs from IMPLEMENTATION PREP3. The lower source and packaging HLD candidate images are byte-identical. This pass reviewed the precise remaining D2 and the Native users of the changed serializer signature. Citations refer to the sealed PREP4 image.

**D2 closes.** The existing resource check precedes the one live occurrence admission under the writer scan guard. That decision provides the admitted immutable witness to normal assembly, the no-reuse retry and full fallback. An offered stale witness carries only the retirement boolean, which `main_part_xml_in` consumes after successful serialization. The writer never repeats that scan after successful output. The nonordinary writer and isolated snapshot pass no witness. The live owner check records the old-slot physical read, each actual uniqueness visit, and each typed supplier comparison. Local counters use checked growth and aggregate telemetry saturates. See `crates/rdocx/src/document.rs:9537` through `:9584`, `:34829` through `:34873`, `:35457` through `:35481` and `:57236`.

The two real warm saves assert two owner admissions for six reached body slots and eight supplier pairs, and preserve all four expected neighbor hits. The moved witness asserts one slot read and declines before any uniqueness scan or supplier comparison. The inactive grouped fixture asserts zero witness and read work. The selected whole route asserts one owner admission despite two child regenerations and the actual Native full writer. See `crates/rdocx/src/document.rs:101065` through `:101080`, `:101125` through `:101134`, `:101247` through `:101257` and `:101262` through `:101293`.

The prior exact-source RED remains the intended observed post-append ordering failure. The integrator reports the eight PREP3 Native controls and Clippy passed. This affected review did not run a compiler or tests and grants no PREP4 compile or installed acceptance. Full installed Taylor, A7, deterministic hashes and canonical verification remain separate.
