# F-X350 implementation microscope, pass 2

**Verdict: 0 defects, 0 smells, 0 nitpicks.** Pass 1 D1 is closed.

Reviewed the nine working files on `work/f-x350-codex` at
`993c0b2fffdf86356232e68c06fabaa9080e12d0`. They add 3,091 lines and
remove 405. The full-index binary diff SHA-256 is
`719d01f99ef8b74d9c2182ee3fa0a404c55aa2ce5048f69b1211a46d390d7cd5`.
The ordinary diff SHA-256 is
`3b81a8eb211260a4ae1b690e04e274652064912a8417ff554d9b8f35a2da9b65`.

## Correctness, contract and OOXML

The newly eligible Main and local related copies check the actual
selected cached run properties at `crates/rdocx-oxml/src/text.rs:20664`.
The supported leaf names, qualified attributes and leaf event boundaries
must agree with the modeled properties. An unrecognized child, a
discarded foreign attribute on a known child, a property-container
attribute or a comment leaves ordinary work to pay for that copy.
The existing fresh related and legacy Form paths keep their own
eligibility checks.

The first-copy control at `crates/rdocx-oxml/src/document.rs:57358`
exercises all 24 combinations of two owner roles, two Field forms and
six physical property payloads. It checks the available interval and
resulting work balance. Preserved output by itself could not detect
the pass 1 defect. Separate controls check a clipped occurrence of
the same key, pending local work during a fresh related copy, an
independent bare Field when a Form declines, and a retired or
byte-equal but distinct original. See
`crates/rdocx-oxml/src/document.rs:57509`,
`crates/rdocx-oxml/src/document.rs:57634`,
`crates/rdocx-oxml/src/document.rs:57738` and
`crates/rdocx-oxml/src/document.rs:57889`.

The related fragment checks namespace usage in its retained envelope.
The scope controls at `crates/rdocx/src/document.rs:111523` distinguish
locally bound names, unrelated attribute literals, unresolved names,
MC prefix lists and QName-valued attributes. The saved and reopened
locked complex Header regression at
`crates/rdocx/tests/regression_test.rs:435752` exercises the alias
that failed on the earlier candidate. The supplemental public cases
also passed for Footer, with both Field forms and the original cache
and flag assertions.

## Panics, structure and tests

The selected copy retains its physical source and uses the same Body
allowance through validation and installation. The local attribute
mask uses fixed storage. The reached role selects the applicable
Field proof. Review of refusal paths, source lifetimes, generated
namespace bytes and allocation order produced zero additional findings.
Both declared HLD files reflect the implemented ownership rules.

The exact linked candidate passed 13 public regressions, 14 Native
unit tests, 12 lower unit tests and strict affected all-target,
all-feature Clippy. The standalone probes passed nine malformed,
unknown or foreign neighbor cases and 48 Header/Footer alias, flag,
iteration and public-route cases. The exact artifact receipt is
`53977fa2107ac0f8a02323787acdf032e74fbb32f91b2946cc1449a3ed750bbc`.
The scoped and standalone result manifests are
`namespace-grammar-scoped.sha256` and `namespace-grammar-standalone.sha256`
in `/private/tmp/s962-f350-current-trace.QiKyyHdS`.

The paired M1 through M10 receipts on the earlier `e4477dc1` source
cover the unchanged transfer, physical identity, work balance,
callback, cache and opaque-property operations. The enabled controls
failed at the intended assertions and the disabled controls passed.
The later namespace changes have independent public and lower-level
qualification on the final source. Full workspace qualification
belongs to the integrated sprint.

## Hygiene

All changes occupy existing source, regression and HLD files. The
worker has no untracked files or generated samples. The tests build
their packages in memory. The retirement receipts account for the
13 obsolete binaries checked in pass 1 and 203 additional diagnostic
files. The disposable mutation source has been retired, with its
patch, build digest and paired result receipts recorded in
`/private/tmp/s962-f350-mutation-build.ZaOwZnM3/retired-disposable-source.json`.
