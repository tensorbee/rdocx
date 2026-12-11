# F408 WIP3 producer-chain microscope pass 2

Defects: 1. Smells: 0. Nitpicks: 0.

Independent affected-source review of the sealed WIP3 packet at `.claude/scratch/F-X408-WIP3-Q2480-Q2482-20261205`. Its authenticated PROJECT manifest has SHA-256 `51faf5982ad36d0e5cace8221f6ff8585ae16f09432aab430f238faef81bf815`. Read the complete Numbering and Document forward diffs, the preservation inventory and the previous implementation review. This pass reviews the three prior remediations and new producer controls. It does not award a compiler or runtime result. Only this review file was written during the audit.

## D1. New ownership control calls capacity on a Cow of a slice

At `crates/rdocx-oxml/src/numbering.rs:7984`, `observed` is the `Cow<[String]>` returned by `word_prefixes_at`. At `numbering.rs:7996`, the new control calls `observed.capacity()`. A Cow of a slice exposes the slice through dereferencing. Neither that slice nor Cow provides the Vec capacity method. The preceding `matches!` assertion does not change its static type. This blocks compilation of the test configuration and therefore the selected lower case gate.

Borrow the actual Vec from the Owned variant for its capacity, retaining the existing actual owner and the dropped-inherited-ownership assertion. Do not convert a Borrowed value into a new owned vector to obtain the measurement, since that would measure another allocation. The source citations refer to the immutable SOURCE copy in the packet.

## Prior defects and remaining assessment

The Document baseline tuple now binds the actual `required` vector at `document.rs:12505`. Its reserve therefore operates on the decoded owner rather than a replacement. The preservation inventory records the three ordinary Properties calls among the explicit inactive-argument migrations.

The Numbering producer now observes the initial encoded binding and alias owners, the first actual Cow clone before shadow removal, successful decoded owned values and subsequent Vec growth. The scalar Borrowed conversion accounts its second actual owner, while an Owned conversion moves the already observed owner. The selected Document scalar and descendant calls pass their real work loan, and the old forwarding wrapper and duplicate returned-buffer billing are removed. Root attribute decoding and borrowed token-vector ownership are observed at their actual producers. The sticky error path preserves completed allocation facts and returns the original semantic error. The complete new controls were inspected, including the failing source expression identified above.

The packet records 1,431 prior whole test functions preserved after private inactive-argument migration and three additive controls. These preservation records and the prior assessment do not establish successful compilation or passing tests. All 24 selected cases remain unqualified for this epoch. Fix D1 in a separate remediation phase, seal the replacement, and obtain affected independent review before the Root compile and whole-case gate.

Review phase ENDED.
