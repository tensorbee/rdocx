# F-X384 corrective microscope, all aspects, pass 4

Reviewed the comparison source, its existing public regression entrypoint and the four F384 HLD paragraphs. The comparison source has 293 additions and 216 deletions against the sprint HEAD. The scoped public addition is the whitespace-format case in the existing F384 negative control.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

## Correctness, contract and OOXML

Pass 3 D1 is closed. An explicitly empty source text item still has its own atom at `crates/rdocx/src/comparison.rs:22136`. Ignoring whitespace removes its characters at line 22143 but a nonempty physical item still contributes its full source and formatting key at line 22155, including when its normalized text is empty. Adjacent equal keys may merge. A distinct key on a whitespace-only run survives for both full-value publication decisions. The guard span comparator always advances at least one exhausted source atom, including for empty normalized spans at `crates/rdocx/src/comparison.rs:13337`. The separate tab, break and raw-boundary branches still require matching atom kinds. Original sources, typed properties and package XML are untouched by this analysis.

## Structure and resource work

S1 is closed. The read pass records a path only for an actual pending merge at `crates/rdocx/src/comparison.rs:14728`. The apply pass skips unchanged slots at `crates/rdocx/src/comparison.rs:14824`, then updates the located nodes of the same detached slot using the existing mutable resolver at line 14829. Recorded paths go to distinct paragraph or direct-run control owners. Coalescing their run lists preserves peer owner coordinates.

S2 is closed. The two lazy iterator elements at `crates/rdocx/src/comparison.rs:13308` retain their modeled format for the lifetime of their corresponding atoms. Multiple comparisons against a split counterpart reuse the same left or right projection at line 13320. Advancing the iterator releases the old projection. There is no additional payload clone per repeated span.

## Tests, panics and hygiene

The public negative at `crates/rdocx/tests/regression_test.rs:429005` compares equal visible text with bold versus italic solely on a whitespace run. It rejects the prior successful zero-revision result at line 429023. This discriminator does not claim a particular supported revision shape. The existing complete accept/reject controls continue immediately after it. guard-five-final.log records five passing Native checks. guard-public-final.log records both F384 and four F387 public checks plus the separate owner-boundary case. The reported older CLI result supplies the negative comparison. The checked span lengths and existing path resolver introduce no additional untrusted-input panic finding. The source changes add no temporary file writer or sidecar. The current qualification outputs are active sprint evidence. No other findings.
