# F-X357 Q1239 borrowed namespace contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

The bounded visibility extension is callable without a new reader, namespace allocation or state lookup. At `crates/rdocx-oxml/src/text.rs:594`, existing EmittedBindingSnapshot::namespace_for_parts scans only the snapshot's retained frame chain. With suffix empty, prefix.strip_prefix(stem)==Some("") requires exact prefix equality. It cannot accidentally match a longer prefix. Reverse local iteration selects the last local declaration, then parent traversal preserves nearer shadowing over inherited bindings. A foreign or empty local binding is returned as such, rather than falling through to a farther Word binding.

Actual scope installation at `text.rs:424` and `text.rs:450` derives declarations from the emitted start. The snapshot representation at `text.rs:516` retains that actual frame through Rc. The lookup itself performs neither TLS access nor mutation. Passing the caller's already-captured snapshot into the numeric-leaf observer therefore preserves the intended operation/frame provenance. Taking another emitted_bindings snapshot inside the observer is outside this approval.

The existing namespace_for_parts consumer at `text.rs:30868` already uses this exact-prefix lookup for generated-name selection. Changing only the existing method visibility to pub(crate), with its body unchanged, adds no decoder, namespace policy, Source credit, public API or module. The numeric observer may compare a nonempty qualified attribute prefix's actual result with the required namespace. An unprefixed attribute must remain unqualified: it must not consult namespace_for_parts("", "") to acquire default-namespace authority. Element-default behavior and attribute behavior remain distinct.

This closes the proposed single visibility hunk in the tenth existing file, plus the explicitly borrowed snapshot consumer in the already-owned numeric writer path. Ordinary None behavior, actual typed decoding/write errors, deferred observation failures and successful copy/range transport remain governed by the previously approved Q1223/Q1228 contract. Implementation, runtime shadow/default controls, strict lint and full165/23 qualification are not claimed here.

Only this report was written. No source, plan, runtime, target, compiler or Git operation occurred.
