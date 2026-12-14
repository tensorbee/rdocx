# F-X394 rebuilt model origin contract, pass 1

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

The full prospective plan has SHA-256
`581e5547d41a878caedf70178fd7f548c66e724df0c95c8d0deb56affc4c4f9d`.
It appends one model-origin section to the canonical plan at
`a867ace77`, whose SHA-256 is
`34fe019f3572c886cbdab29d8b413753d521b2262291cad62d6309cd33b05dba`.
This contract review used the sealed worker diff
`b34d7f701ab217020142ddbc44c6039b77fbd56450a87393866b9416284f8492`.

## Ownership and error order

The direct and copied readers create a private numeric origin after
the actual child parse and exact roundtrip succeed. The checked
increment declines the optional proof on exhaustion. A cached clone
carries the same read origin. A separately parsed equal item has its
own origin and an untracked item has none. The new hidden consuming
method installs the actual child, preserves its existing namespace
result and binds its returned allocation and slot only on an origin
match. Native consumes the real returned child at assembly.
`crates/rdocx-oxml/src/document.rs:24902`,
`crates/rdocx-oxml/src/document.rs:25069`,
`crates/rdocx/src/document.rs:18074`.

The mandatory byte partition retains its original checks. An optional
correction also requires the matching Body child count and exact
protected retained owners at their physical slots. The changed slot
receives its original Native validation. Its bytes contribute no
retained correction authority. The Note branch still checks the actual
removed bytes. At application the exact model and byte allocations
presented at the successful seal must both be unique. The code
preflights every edited model carrier and its single strong owner
before writing to either destination.
`crates/rdocx-oxml/src/document.rs:8575`,
`crates/rdocx-oxml/src/document.rs:24455`,
`crates/rdocx-oxml/src/document.rs:25219`,
`crates/rdocx-oxml/src/document.rs:25432`.

## Evidence and remaining qualification

The Taylor append log digest verifies as
`34c2aebdf2724ada1095a564b34e454d09f08bcdcd4ded05ff332c15c88cc1eb`.
The three edits preserve all 35 authored zero values after reopen.
The cited scoped Lower and Native observations apply to their sealed
source. The origin uses no separate per-read allocation. The plan
accounts for larger records and temporary proof storage, retains the
existing memory and latency measurements, and requires the Rust
signature census. Implementation review, lint and installed candidate
qualification retain their own source and result requirements.
