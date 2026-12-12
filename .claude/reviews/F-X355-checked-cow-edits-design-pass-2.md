# F-X355 checked COW edits design review, pass 2

0 defects, 0 smells, 0 nitpicks. D1 is closed.

Reviewed the canonical plan against e34296c34. The design diff has SHA-256 2e34666a4faae21bf15c05205d799b08ab4c3173159271a20754099391c1a71b. Source citations refer to the F-X355 worker. This pass assesses the design.

## Ruby validation, replacement and retirement

The rule at .claude/plans/F-X355-design.md:5521 selects the existing checked replacement whenever any segment of the accepted path is a revision. Native first validates the accepted owner and Ruby slot at crates/rdocx/src/paragraph.rs:1206, then applies the base selection and scalar-offset checks to the detached run at :1222. The unchanged lower boundary returns at crates/rdocx-oxml/src/text.rs:13121. The outer replacement is independently fallible at crates/rdocx/src/paragraph.rs:1226. In the revision case the prefix check precedes the candidate copy at crates/rdocx-oxml/src/revision.rs:1262, and refresh succeeds before the assignment at :1276. An inner failure cannot install an enclosing candidate. The plan retains this order and retires the group on that assignment, including a successful zero or end offset. A control can itself contain a revision, as shown by crates/rdocx-oxml/src/content_control.rs:2419. The rule covers that route.

The public predecessor client f355-ruby-boundaries.rs uses the real recursive run path, a two-character Ruby base and a revision with surrounding whitespace. The 16 recorded public outcomes in f355-ruby-boundaries-bridge3.log distinguish both boundary successes under a revision, which changed the serialized XML, from all four direct and inline-control boundary successes, which preserved it. Interior splits changed all three healthy outputs. Each valid offset under the foreign prefix reached the original prefix error with its output intact. Offset three returned the scalar-offset error for all four subjects. The required successor controls at .claude/plans/F-X355-design.md:5530 and :5540 check actual output, repeat save, reopen and lower group eligibility. The predecessor establishes the public result and bytes. Eligibility remains a separate implementation gate.

## Other effects and hygiene

The direct and inline-control terminal assignments at crates/rdocx-oxml/src/text.rs:22848 and crates/rdocx-oxml/src/content_control.rs:2403 still govern committed callback replacements. Run removal keeps the candidate installation at crates/rdocx-oxml/src/text.rs:23220. Bookmark failure keeps the provisional-entry rollback at :24370 and :24393. The revised Ruby selection introduces no new ownership copy, public method, staging obligation or change to those partial effects. The four checked methods, 49-method lower inventory, HLD obligations and downstream caller checks remain at .claude/plans/F-X355-design.md:5488 and :5547.

The tracked design change is confined to the existing plan. The predecessor client and compact log remain outside the tree. No additional correctness, coverage, API, structure, performance or hygiene finding.
