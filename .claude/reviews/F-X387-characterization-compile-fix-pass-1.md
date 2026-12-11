# F387 characterization compile repair, affected pass 1

Independent reviewer: Root Codex, separate from carrier author /root/f399_implementation. Defects: 0. Smells: 0. Nitpicks: 0. This is the bounded affected review of the seven actual compiler-error corrections, not a repeated whole preflight or a runtime result.

Read characterization2 HANDOVER, full mechanical diff, prior failed-build disposition and current pinned carrier. Current carrier SHA1afc133be7810f0695810f6a8818573b0b23d18e3d2b4b1a16a5fe1d224eb3dc authenticates. The six digest sites at `.claude/scratch/F-X387-characterization2-20261128/comparison-characterization.rs:31803`, `:31808`, `:31873`, `:31905`, `:32017` and `:32074` now format each actual digest byte with two lowercase hex digits and concatenate the complete array. Input bytes, digest algorithm and output value contract are unchanged. This uses the existing supported formatting pattern without a helper or dependency.

At the same carrier `:31980`, the MX oracle now matches the actual content vector as an exact one-element slice containing Run with literal one two. The existing outer one-control slice and inner exact cardinality remain mandatory. This corrects the authored type mismatch without accepting arbitrary or multiple content, changing fixture shape or weakening owner/source predicates.

Every other test, input, shipping callable, Source role, observation count and error disposition is unchanged. Consume independent full characterization preflight a7c5777e for that unchanged scope. The actual prior build failed with six E0277 diagnostics and one E0308, with no selected executable, catalogue, body or product RED. Original carrier and logs remain preserved.

The bounded corrections are suitable for one fresh build and the originally granted exact bodies. They do not prove compilation, F387 support, provider completion or any final gate. Only this review file was written in this affected pass. Review END.
