# F358 Q2923 private witness visibility review

Defects: 0. Smells: 0. Nitpicks: 0.

Review phase ENDED. Authenticated the amendment manifest and read the full source-grounded reuse/visibility census and proposal20b145f9. Existing RubyFieldPublication is crate-visible at text.rs:11623, while FieldSource is private at26432. A transparent alias cannot hide the private payload of that enum variant. Promoting FieldSource or shrinking the existing handback interface would change unrelated visibility and is unnecessary.

The exact two-private-field crate-visible DATA record resolves that concrete boundary inside existing Text. It encapsulates the actual completed-source Weak and independently observed full Field interval. No method, constructor, getter, forwarding API, new trait or generic behavior is added. Existing carriers have different read, namespace, geometry, registry or transaction meanings and do not fit this completed immutable witness. See Q2923/PROPOSAL.md:7 and19 in the candidate packet.

The explicit nominal-type exception preserves Q2920's actual extent handback, the finite eligible kinds, original-first failure rules, owner/Field/path/unique-row proof, standard versus charged equality and atomic relocation. Copy and actual size_of account for its real layout without guessing tuple equivalence. Source stays weak and private, with no new bank, Source permission or lifetime extension. Independent actual source review and compilation remain required. This contract review supplies no implementation or test result.
