# F352 Q497 Native namespace source pass 2

Independent finite Q506-Q509 strict-only source revision2 assessment. **Defects: 0. Smells: 0. Nitpicks: 0.**

I authored earlier adjacent F352 Body source and Q493/Q504 supporting analysis and independently assessed the Q497 contract. I did not author this strict-only candidate or execute its Q497 check/Clippy epoch. The earlier work is comparison context, not self-review of this separate candidate.

## Authentication and scope

Read HND first, complete SOURCE-PROOF, EDITS, PROTECTION, CALLER-AND-OBSERVERS, full directional diffs and relevant actual source/caller context. Read the four actual strict primaries and current sole F352 Q506-Q509 selection. Authenticated all16 manifest members and all10 authority/custody/source pins. Manifest SHA-256 is `fd35115112cded967120c2674c44eb7a1709b80ef5cc3ede8c36410d87afaf3d`. Sole F352 is `3ebd7ee22dfff3a70164fc4aabb7374de5d10d4af2bee3cff13695a8705474ac`.

Native before `ea7fac2fb392d7bd4446e9a1956c93c8e5eef1c01a1934abbe84a403b35d38bf` becomes `ea76a4ddad65d6e85d9aee57d1784d2ab797fdbd57370ac184df4022278a0a71`. Template before `f60e2998e39bd6f400487325b54abb243529a8956e098ef0a6f1e0dc6e0402a2` becomes `5fdf9fd43c8d6cfcdfe524f7dd60fdd66e4e5a083e3b93e4428b87f87ca5c75e`. Before images match the pinned actual Q497 INPUTS5567 epoch. Independently applied and reversed all four literal edits and reconstructed both full directional diffs for both files. Every byte outside those exact edits is unchanged.

The 5567 ordered roster rows preserve membership/modes with only Native document.rs and template.rs changed. The other5565 rows remain exact. These are frozen source and virtual-candidate checks, not a fresh live inventory or new execution.

Below, N denotes `.claude/scratch/F-X352-q506-q509-strict-source-revision2-20261121/prepared/crates/rdocx/src/document.rs`. T denotes that packet's `prepared/crates/rdocx/src/template.rs`.

## Assessment

Q506 and Q507 retain their actual package_authoritative_body_source and package_authoritative_body_fragment calls, arguments and surrounding extraction/replay order. T:2125 and T:2144 replace identity map_err with inspect_err. The Result retains its original Err payload while the synchronous observer borrows it. The same question mark propagates that payload afterward. No error transformation, clone, classification, retry, alternate output or Result path is introduced.

The cfg(test) blocks at T:2126 and T:2145 retain the exact scoped/byte formatting literals, with a borrowed local alias to keep the original error interpolation. Display through that reference preserves the actual Error formatting operation. Ok bypasses observation. In non-test builds the observer body has no I/O and its underscore-prefixed operand avoids a named unused binding. The borrow ends before propagation and ordinary cleanup. Existing output extraction, work, map and Source operations remain in their original order. No suppression replaces the diagnostics.

Q508 at N:33384 keeps cfg(test) around the whole condition. The typed-unchanged boolean remains first. Package lookup occurs only when it is true, then the same borrowed XML reaches the same observation once if Some. The XML borrow ends before following namespace-scope assignments. The let-chain neither adds a non-test package read nor changes the observer's actual output.

Q509 at N:59664 removes only an explicit dereference in the existing lines iteration. Its actual add_paragraph parameter is &str at N:42568, so the existing auto-deref coercion supplies the same string from the &&str binding. Inputs, iteration, save/open setup and assertions are unchanged.

The Q497 canonical-conflict classifier at N:3338, its four actual consumers, root/default/nested refusal policy and optimization fallback remain protected by exact outside-edit equality. The flush continuation contains only the selected cfg(test) idiom change. Original C/S1/S2 and all Q497 assertions/fixtures remain exact. Native and Template test attribute counts are unchanged. Independently compared the complete ordered Native observer identifier lines: all25 occurrences, comprising the definition and24 calls, are exact ignoring indentation. Template diagnostic strings remain exact. No lower/glossary/Q493/Q504 implementation changes occur.

## Findings and disposition

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The finite candidate is suitable for Root's separate overlay and actual type/strict/affected-body selection. No Rust, formatter or body was run in this review, so strict-clean and semantic success remain unearned. Q497 semantic acceptance, Q493/Q504, SourceReady, funding/provider/formal and final gates remain separate. Only this report was written. No live tree, target, controller, process, probe, held tree or new execution was accessed. End of pass.
