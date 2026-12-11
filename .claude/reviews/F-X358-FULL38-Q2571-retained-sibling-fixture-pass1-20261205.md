# F358 FULL38 Q2571 retained sibling fixture review

Defects: 0. Smells: 0. Nitpicks: 0.

The bounded test-only correction is clean. It supplies a genuine unchanged retained target while a different sibling forces the original normalization. It does not resolve or waive the separate changed-child consumer failure.

## Evidence

Read the frozen HANDOVER first and audited the complete test delta and actual whole body. Independently authenticated all43 manifest members. Manifest SHA256 is `b4974abe4d8c7699313208382a8099ff93119506fa65c48537c4418a4fbbb267`. Actual Text SHA256 is `3a4590f9e65b788787d5f31ad4e4ed8d7d0d4922666353d7e17caefee9b86a86`.

All following source citations refer to `.claude/scratch/F-X358-FULL38-Q2571-RETAINED-SIBLING-FIXTURE-20261205/AFTER.text.rs`.

- The first child is actually edited before normalization. Only a Weak witness is taken from the unchanged second child. After the original normalization succeeds, the fixture requires exactly two returned children and checks their distinct edited and retained values. It then requires the Weak witness to upgrade to the exact source Arc held by the actual returned second child. See AFTER.text.rs:64281 and AFTER.text.rs:64291.
- The upgrade is consumed by `is_some_and`, whose closure owns and drops the temporary Arc before the assertion ends. No upgraded strong reference is retained into the observed writer. The existing children vector holds borrowed Field references, not cloned source Arcs. The Weak remains a witness rather than a source owner. See AFTER.text.rs:64295 and AFTER.text.rs:64299.
- The existing successful stored-buffer Arc and Cache/key preconditions remain. The additional predicate requires that same child key to be a real RetainedField Cache row. Neither equal bytes nor a dead edited-child pointer is accepted as provenance. See AFTER.text.rs:64303 and AFTER.text.rs:64309.
- Missing-entry and different-buffer negatives are preserved. The actual observed writer must emit the changed first result. The retained child still needs the unique matching Cache publication, Cache path, valid emitted extent containing the retained payload and healthy publication. Original ingress state must remain exact in every mode. See AFTER.text.rs:64312, AFTER.text.rs:64321 and AFTER.text.rs:64327.

Independently compared complete before/after images. Outside the one existing Q2562 body they are byte-exact, including the entire production prefix and original22 bodies. The complete forward and inverse diffs match those images. The7807-entry tracked dictionaries differ only at Text, preserving all other entries and modes.

## Limits

The corrected fixture and current23 are UNCOMPILED and UNRUN here. Actual scoped feedback must still establish the positive and both negative modes for Simple and Complex carriers. Historical FULL37 failures and separate current/read identity obligations remain. No Source, Math, M11 or whole-provider acceptance follows from this review.

Review ENDED. Only this report was written. No source, progress, runtime or fixture remediation was performed.
