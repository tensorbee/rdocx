# F-X362 working diff, all aspects, pass 3

Reviewed ten product, test and HLD files on 39c634d16. The patch contains 3357 insertions and 646 deletions. Its SHA-256 is 24123140ff1deb62557851bdbf799275b7f95615348e0386f7c533cb751bb429.

**Verdict** 1 defect, 0 smells, 0 nitpicks.

## Contract

D2's runtime issue is closed. The shared constructor preserves the provider's actual optional original declarations at `crates/rdocx-oxml/src/text.rs:26243`. The ordinary writer holds its complete frame through content publication at `crates/rdocx-oxml/src/text.rs:26322`. The test at `crates/rdocx-oxml/src/text.rs:62332` distinguishes absent, present empty, populated, Source, and Publication without an original context.

D5. The exact private tuple in the approved Q1673 contract at `.claude/plans/F-X362-design.md:2204` disagrees with the implemented middle element at `crates/rdocx-oxml/src/text.rs:1724`. The corrected provider requires the captured frame to survive qualification and general content writing. The worker carries the actual frame in this element. This preserves the ordinary writer's lifetime and avoids another parse. Reconcile this private representation in the canonical design and obtain the worker's acknowledgment or use the contracted representation with the same lifetime and work behavior. The source-published methods and optional original layer are unaffected.

## Other aspects

The ordinary writer and terminal call the same constructor at `crates/rdocx-oxml/src/text.rs:26318` and `crates/rdocx-oxml/src/text.rs:34822`. Inspected the scalar eligibility guard, the distinct emitted and original bindings, the scoped installation in the ordinary writer, and the explicit destination for discovery. No new correctness, OOXML, panic, structure or test finding. Earlier exact-base public and alias failures remain in the integrator's qualification. Scoped Clippy passed on the frozen diff. Final focused execution and the hash result are pending.

Pass 2 S2 is closed. The generated samples directory is absent and the only untracked worker files at inspection are the first two reviews. Active evidence remains necessary for integration. No hygiene finding.
