# F-X393 final reopen test source pass 1

Prospective bounded source assessment of the unapplied existing-Document test tail, SHA256 `0267b330d6c829081dbb9db60915df3c3ffa21200f13247873b6665429662c4f`. No patch, compilation or runtime performed. F376 retains Document ownership until its authorized release.

Verdict: 1 test-coverage defect, 0 structural smells, 0 nitpicks.

## D1, final error assertion does not establish the required error identity

Worker `.claude/scratch/F-X393-R5-final-reopen-tail.rs:27`. Contract `.claude/plans/F-X393-design.md:162` and R5's literal error/type/priority requirement.

The test only requires the displayed error to contain entry count. This does not assert the promised Native error type or the existing hook's specific final-reopen error. The hook at canonical `crates/rdocx/src/document.rs:31288` uses the existing zero-entry read limit, and the existing package rejection at `crates/oxml-opc/src/package.rs:577` is PackageLimitExceeded with kind entry count and limit0. Native preserves its Opc wrapper at `crates/rdocx/src/error.rs:8`.

Require that exact existing error variant, kind and hook-specific zero limit, together with its normal message observation. Keep actual hook consumption, callback, model/package/notes/bytes and subsequent success assertions. This is a test discriminator correction, not a new hook, accessor, error class, allowance or production limit change. No failure credit exists before execution.

## Expected boundary and applicable controls

The three public routes dispatch to the real template grammar at canonical `document.rs:53330`, `:53335` and `:53349`. The template's final preparation/reopen precedes explicit evaluation drop and commit at worker `crates/rdocx/src/template.rs:3247`. The existing private flag is consumed only after prepare_staged_package succeeds at canonical `document.rs:31286`. Its actual consumption plus the exact error assertion can distinguish reaching the intended reopen from an earlier fixture, parsing, source, callback or preparation refusal.

The proposed fixture uses real body/header/footnote scalars and records the immediate caller after its original successful save. It sets the existing flag immediately before rendering, captures the actual Result, disarms/checks the flag before interpreting that Result and requires all three formatter callbacks to complete in formatter mode. Package parts, complete main model, notes and saved bytes must remain equal. The next unhooked render and reopen then test that the caller remains usable. These are substantive staging/atomicity observations, conditional on actual premise admission and hook consumption.

The flag remains private inside its existing Document test carrier. No public test API, lower helper, Source role, credit, quota or new injection mechanism is proposed. The test must remain unapplied while F376 owns Document. A hook not consumed or an earlier refusal is an unqualified attempt with later assertions unvisited, not a late failure witness. The actual number/location of callbacks and successful count remain prospective until observed.

This assesses only the supplied final-reopen discriminator. It does not qualify the broader R5 real-producer/namespace failures, complete R4/R6 owner/callback behavior, all R1-R6, mutants, HLD, scoped checks or full independent microscope. No source lease, fixed runtime, LOCAL/provider or final acceptance follows. End of bounded review.
