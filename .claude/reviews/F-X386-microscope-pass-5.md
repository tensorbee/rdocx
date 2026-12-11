# F-X386 affected microscope pass 5

Scope: Q839 supported generated-collision fixture replacement only, following the ended fixture contract assessment. Governing contract: `.claude/plans/F-X386-design.md:512`. No execution performed.

Defects: 0. Structural smells: 0. Nitpicks: 0.

Authenticated all five ordinary members and manifest SHA256 `8857281ad71e5c4b07be6ec021be9cac90225bd741c66979c0786cfd977169c2` in worker `.claude/scratch/F-X386-q839-repair`. Current comparison.rs matches fixed SHA256 `d10cbb2d01f30dd43559c84410d02348c89fdd65808bf472b3388f05b57f4927`. EDIT.json contains one unique old body and one unique new body. Literal forward replacement and inverse restore the complete files exactly. Both unified diffs match their respective transformations. Prefix and suffix outside this test body are byte-exact. The other seven frozen files still match freeze2 identities, including revision.rs, both public carriers and all four HLD files.

The replacement uses the same paragraph opening and supported w:t opening in both actual documents. Inherited occupied rdocxPr/mc bindings are used by paragraph attributes and MC tokens. Distinct child-local bindings are used by text attributes, opaque QName lexical tokens and MC tokens. No opaque direct run siblings remain. Only the original absent versus edited bold properties differ. See worker `crates/rdocx/src/comparison.rs:26856` and `:26865`.

Producer qualification precedes collision assertions: both actual current and reopened pending documents must expose exactly one RunPropertyChange, no qualified ins/del, exactly one qualified rPrChange directly under qualified rPr/run, and the actual expanded prior-absent state. See `comparison.rs:26959` and `:27024`. The fixture therefore cannot receive collision credit merely from whole-run replacement.

The observer retains the exact source text opening, inspects effective scopes at the actual first paragraph and text element, and verifies decoded expanded foreign attributes, both MC attributes and opaque lexical values. It then checks generated state and MC expanded names, fresh preferred-prefix alternatives, the bound state token and local declarations. It does not require foreign mc at the document root. See `comparison.rs:26880`, `:26912` and `:27030`.

Both literal destinations retain resolution count one, actual current and reopened opaque observations, absent versus present-bold model checks, unchanged text/sentinel, no remaining revisions and zero revisions after comparison to the corresponding literal source. See `comparison.rs:27056`. Existing ordinary positives and earlier failed fixture/diagnostic receipts are untouched by this exact single-body replacement.

This is zero-finding source review of the affected repair. Corrected CHECK and the Q834 body are separately pending at this review boundary. No GREEN result, mutation credit, scoped gate or final acceptance is inferred. D4 remains execution-dependent, and the mandatory Word observation remains open.
