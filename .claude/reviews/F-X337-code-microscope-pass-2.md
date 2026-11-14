# F-X337, code microscope, pass 2

**Reviewer**: Codex agent `/root/contract_337`, independent of the implementing INT.

**Reviewed**: `--working` on `work/f-x337-codex`, Base `6ed1d07844d82087faac3deda1cf7b0b3c5531f8`. The complete four-file diff is 488 insertions and 42 deletions, SHA256 `a4903357f3cbfb09172d2585c1c555ec940e03229ea4ac9850a8587f0a174cc2`. This pass is narrowed to pass 1 N1 remediation and identity of the previously reviewed inputs.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. N1 is closed. The independent local microscope requirement is satisfied for these exact inputs. All final sprint riders remain pending.

## Defects

Zero defects found.

## Smells

Zero smells found.

## Nitpicks

Zero nitpicks found.

## Remediation and evidence

The only change since pass 1 is `.claude/plans/F-X337-design.md:50`. A direct comparison with the authenticated pass 1 export confirms one replaced line and no other plan change. The reference now points to `docs/hld/12-testing-strategy.md:5526-5529`, with the textual anchor "HTML parser errors and strict nesting checks". The actual paragraph identifies the pinned official cmark-gfm parser with tables and strikethrough, independent structure checks, negative controls, corpus hashes and producer authentication. This resolves N1 without changing the contract or acceptance scope.

`REVIEW-SOURCE-2.json` and the actual Git diff agree. The corrected plan SHA256 is `946495137a357e86bd3937525488abce20c7315b1caa3d07d542205031e69282`. Product `b6398b97`, regression `7b35beb0` and HLD10 `82fd4d4f` retain their exact full hashes from pass 1. Pass 1 itself remains unchanged at SHA256 `80797b0f58cbad6dc2e16fda2d8cb5c2576e37a620e92feae8a6a5f8d397bb0f`.

The already audited body RED/GREEN, exact-character guard, semantic mutants, 47-command matrix, scoped controls, sample/hash evidence and eight independent field challenges remain applicable because their product, tests and HLD inputs did not change. Their actual limitations and failed attempts remain as recorded in pass 1. No Cargo run or broad suite was repeated for a citation-only correction. This pass does not convert the initial CLI or sandbox failures into first-pass success, qualify away F349 projection losses, or discharge native, hosted or final integrated riders.

## Not found

The narrowed correctness and contract check found no new issue. Product panic, OOXML, test discrimination and structural observations are unchanged from the independently audited pass 1. No outside finding was confirmed. No implementation, status, baseline or source file was changed during this review. Return worker write ownership to the INT.
