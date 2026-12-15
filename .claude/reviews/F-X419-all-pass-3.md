# F-X419 corrective microscope, all aspects, pass 3

Reviewed two existing Native tests in comments.rs and document.rs. The scoped diff changes 16 lines of assertions and comments and removes seven. The accepted plan calls for avoiding redundant eager publication between mutation and save at `.claude/plans/F-X419-design.md:27`.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

## Correctness and contract

The replacement test still creates the original physical input, changes one literal through the public API and checks the independently mutated expected model, untouched companion parts, part membership and measured paragraph work. Only the final main-part observation at `crates/rdocx/src/document.rs:114219` changes. Public part_xml stages the output at `crates/rdocx/src/document.rs:55188`. The fixture uses ordinary UTF-8 XML and the test compares its complete bytes to the expected model serialization. It would fail on a public output that still contained the old literal.

The anchor test retains the original paragraph set and public add and move calls. The exact changed-slot vector is now [5] at `crates/rdocx/src/comments.rs:7251`. It also checks the publicly resolvable anchor text at `crates/rdocx/src/comments.rs:7257`. The separate move still exercises a full publication and checks the post-move slots. The correction preserves both the selected paragraph's mutation and the identities of untouched paragraphs.

## Tests, panics, OOXML, structure and hygiene

The two corrected tests pass in reconcile-four.log, and the comment selector also passes in wrap-ruby-and-comment-final.log. The checks compare equal-bound slot inventories and inspect the normal public results. The changes introduce no unchecked product index, XML writer, abstraction, filesystem writer or fixture. No findings in these aspects. No new performance or binding claims follow from the two tests.
