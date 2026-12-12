# F-X362 working diff, all aspects, pass 5

Reviewed ten files on 39c634d16, with 3373 insertions and 646 deletions. The frozen digest is 681437870aa69fcb61ba1ac884fd69596d15cdbf60fa9eff13064e5e6b8d1605. The only change since pass 4 extends the existing real Field-copy countdown.

**Verdict** 1 defect, 0 smells, 0 nitpicks.

## Tests

D6. The new route at `crates/rdocx/src/document.rs:144284` ends the countdown at `crates/rdocx/src/document.rs:144290` for either a lower refusal or a successful absent selection. The approved scoped view owns a real source and selection must return its terminal failure. A route that returns `Ok(None)` exactly when its allowance runs out passes the count comparison. Require a real error on each route and compare the selected route's terminal error with the real lower route. Keep the separate unscoped absence contract.

## Other aspects

The budget comes from the actual physical Field, and the 0, 1 and 20 inventory-read controls and separately paid duplicate owner remain. An independent scratch M9 run exhausted the safety cap with the literal-input substitution. The stable product, OOXML behavior, structural and panic checks from pass 4 still apply. The mutation archive and pinned binaries are in use by the local qualification. The worker has no generated samples. No additional correctness, contract, structure or hygiene finding.
