# F-X355 retained property origin design review, pass 1

3 defects, 0 smells, 0 nitpicks.

Reviewed the eight methods at .claude/plans/F-X355-design.md:5563 on canonical cc58f5fb5. The whole plan SHA-256 is 606d2b4a5b1b62468a0b95075bb0e8a714c3c0389f0b61f01844c059ca4a674b. Source citations below are relative to the F-X355 worker.

## D1. The helper returns suffix coordinates after the delimiter

The read contract at .claude/plans/F-X355-design.md:5593 calls the existing helper's return an exact insertion interval. In crates/rdocx-oxml/src/text.rs:37330 the producer writes the opening name and attributes, then appends the namespace attributes at :37332. It writes the closing delimiter at :37346. Only then does it record the old opening end and the new output length at :37347 and return that pair at :37384. These positions locate the unchanged suffix in the input and output. In a Start event they lie one byte past the respective attribute boundaries. In an Empty event they lie two bytes past them. Interpreting that pair as an output interval can exclude the beginning of the generated attribute and include the closing delimiter. The no-insertion branch at :36631 returns zeroes.

Have the producer observe the actual output length immediately before and after the declaration loop, without changing the old suffix coordinates or source map. Test the actual output slice for both delimiters, multiple inserted attributes, and an authored neighbor before the inserted bytes. The separate canonicalized-opening branch at :37374 grants no incoming authority over the copied opening.

## D2. Positioned borders and tabs bypass the designated property writer

The writer path at .claude/plans/F-X355-design.md:5620 covers a plain positioned raw child at crates/rdocx-oxml/src/paragraph_properties.rs:4140 and the unpositioned loop at :3248. A retained border envelope can also carry attributes added during parsing at :1233 and is installed at :1270. The actual border writer merges the current and selected source carriers at :4060, checks the merged result, applies both existing omission helpers at :4068 and writes directly at :4079. The selected tabs route likewise closes a source at :1278, merges it at :4104 and writes directly at :4124. Neither merged result passes through the designated write_ppr_raw. The existing predicate at crates/rdocx-oxml/src/text.rs:36815 uses parent binding and protection, without per-occurrence origin.

Specify how each reached producer transports proof for the exact opening bytes it actually copies, including a replaced or rebuilt opening. Selectively omit only after that correspondence is established. Preserve the existing merge, error, Styles observation and prepaid write order. Pin selected and duplicate border and tab carriers with authored and generated partners and a changed modeled child. The plan's separate pBdr test obligation at .claude/plans/F-X355-design.md:5604 alone leaves both merge decisions unspecified.

## D3. A disjoint run loan still exposes recorded run occurrences

The proposed runs_mut at .claude/plans/F-X355-design.md:5567 lends the entire mutable vector. Its disjointness from paragraph properties at :5611 suffices for property records. The same design also calls for separately observed Run occurrences at :5604. Each public CT_R directly exposes its mutable raw bytes and positions at crates/rdocx-oxml/src/text.rs:12761. An external caller can overwrite a raw attribute in the same allocation, swap sibling runs or move a run from a different owner. The non-owning allocation identity and interval at .claude/plans/F-X355-design.md:5653 can survive an in-place edit and would incorrectly authenticate its replacement. The public candidate at :5568 can likewise replace every run while physically retaining the old pPr.

Define the proof lifetime independently for each domain. Retire every observed member reachable through a run-vector loan before returning it. On content replacement, retain only observations belonging to the physically moved properties. If an append must preserve observations on preceding runs, use a bounded append that lends only the new run or demonstrate a distinct already authorized path. Native add_run actually appends and returns only the new run at crates/rdocx/src/paragraph.rs:1158. Specify external safe-Rust controls for in-place replacement without allocation and for a foreign candidate, alongside the unchanged-property positive. The unrestricted paragraph loan already requires retirement before lending at .claude/plans/F-X355-design.md:5608.

## Other affected contracts and hygiene

The owning read and immutable paragraph view can outlive the caller's input bytes without retaining a dereferenceable pointer into them. The old standalone admission and finishing charge are at crates/rdocx-oxml/src/text.rs:25220 and :25240. Alignment changes only jc at crates/rdocx/src/paragraph.rs:1590. The proposed set_text move occurs after the genuine clone and bookmark checks at :1020 and :1060, keeping their old error priority.

The empty-own path must preserve the genuine single-item complete-document writer, absent section, actual owner scan, cardinality check and closure at crates/rdocx/src/document.rs:21931. The nonempty-own path passes empty ancestors into its actual singular writer at :50695. Its conservative and selected writes share the work created at crates/rdocx-oxml/src/document.rs:26049. Placement, relationship admission, comment reconciliation and checked reopen remain downstream at crates/rdocx/src/document.rs:48312. Returning optional metadata separately keeps its first failure available at the candidate commit boundary without preempting those mandatory operations. The plan requires external signature, HLD and compatibility checks at .claude/plans/F-X355-design.md:5650.

The canonical amendment is confined to the existing plan and this review introduces one review report. No additional structure, resource, API or hygiene finding.
