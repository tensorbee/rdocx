# F-X393 test snapshot source pass 1

Bounded Q857 correction review. Defects: 0. Structural smells: 0. Nitpicks: 0. No execution or source changes performed.

Authenticated all five ordinary members and manifest SHA256 `a7a5eb90f1874e609e983d8de5a16510d18c7f708495371b674eed288e9d3b37`. Both full-file forward/inverse diffs are exact. The recorded two-edit chain produces fixed template SHA256 `3175fa96b7d48d50af927dcdd1ec170f946c5338e3f72a488804921b2f355285` from the previous 5a7d81db image.

At worker `crates/rdocx/src/template.rs:6599` and `:6921`, the two test output snapshots use to_vec instead of cloning a borrowed slice. They now own the saved part bytes across the local reopened Document's lifetime. The copies are explicit test comparison snapshots, after rendering/reopen and outside observer windows. No product carrier copy, Source authority or producer observation is introduced.

The complete diff contains only these two substitutions. Every predicate, input, expected value and selector remains unchanged. The 233450-byte product/observer prefix is byte-exact at SHA256 `890c2995f58e8eca5b905b1fe52a36587bf432f5c09bcfcb250b0789bcd419fb` and still matches current source. Prior bounded source assessments retain their stated scope.

The earlier CHECK101 occurred before library/catalogue/body qualification and remains an unqualified compile attempt. Corrected compilation and all actual body outcomes remain pending. No semantic RED, fixed success, full microscope or LOCAL/provider credit is inferred. End of affected review.
