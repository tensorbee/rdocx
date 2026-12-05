# F358 completed current contract review, pass1

Defects: 1. Smells: 0. Nitpicks: 0.

Review phase ENDED. Authenticated all12 contract1 manifest members and read the complete proposal5298e7fe. This is an independent source-contract review, not an implementation or runtime pass.

D1, Q2897. The proposed optional Weak witness lacks a complete equality implementation decision. The existing RubyFieldPublication derives PartialEq and Eq at crates/rdocx-oxml/src/text.rs:11621. Adding Option<Weak<FieldSource>> at its Cache variant11637 prevents retaining these derives. PROPOSAL.md requires row equality to include optional shape and Weak pointer identity but does not specify how the existing derived equality and its consumers remain valid. Complete that representation decision and actual consumer census before implementation. Preserve equality of every existing variant and field, without a new wrapper, strong owner or lost public behavior. Implementing the existing standard equality traits explicitly is an available bounded option.

The original-first missing-entry restriction and separate completed owner context address the documented source gap at text.rs:112637 and112851. The genuine completion seat at114894 updates the selected actual Cache and optional Program rows after receiver traversal. These observations do not identify the unprinted failing reference or qualify a future marker. All retained-original requirements and original failing whole cases remain mandatory. The separate Q2489 probe is not selected by this review.
