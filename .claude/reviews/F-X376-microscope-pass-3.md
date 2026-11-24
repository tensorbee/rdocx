# F-X376 affected microscope pass 3

Scope: Q855 historical F293 merge-tail expectation only. Defects: 0. Structural smells: 0. Nitpicks: 0. No execution or source changes performed.

Authenticated manifest `01c555ce628ab9a924f7b4256e38182137ce191d5c6c9c5a20f52b4898a51e0e` and its five ordinary members, six packet files including the manifest. The complete before/fixed unified diff is exact. Current table.rs matches fixed SHA256 `e34d535432f9845d717a41aab954ebb46488b4e520d2233a8545d672c03c5011`.

At worker `crates/rdocx/src/table.rs:5445`, the old comment and merge-only expected text/count are updated for F376's approved semantic retention. The test captures both complete actual pre-merge CellContent vectors, qualifies two paragraphs and actual numId7, then requires their exact retained concatenation, Total followed by a newline and count two. This strengthens the assertion around the intentional new behavior rather than reducing preservation to text.

All preceding span refusal/error/full-candidate assertions, production prefix and other test bodies are byte-exact. The unchanged checked span still refuses the same numbered target, while merge now retains it under its distinct approved policy. No direct admission, first error, loader or comparator is relaxed.

The original four-pass/one-failure current-controls attempt remains historical evidence. Corrected affected execution, remaining controls, meaningful mutants/restoration and scoped gates are pending at this review boundary. Prior unchanged-body evidence retains only its explicit source applicability. No new runtime or LOCAL/provider acceptance is inferred. End of affected review.
