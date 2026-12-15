# F-X362 working diff, all aspects, pass 8

Reviewed ten product and HLD files against 39c634d16, with 3644 insertions
and 699 deletions. The diff digest is
3b1c076f794e5d8ebe3bf27276ab6cfa0559f073e2bde5f44034c29c73dc8f0b.

**Verdict** 0 defects, 1 smell, 0 nitpicks.

## D7 closed

The public renderer now reaches the inventory selection at
`crates/rdocx/src/document.rs:63059`. Frozen writer records and actual
assembled output feed the same operation-owned source to the scanner.
The publication path still repeats and finishes its independently owned
output. Per-block work, namespace closure and cached-frame fallback retain
their original owners. The concrete selection introduces no generic or trait.

The public positive at `crates/rdocx/src/template.rs:11720` counted one
normalized source borrow at each of 1, 8, 16 and 32 notes and preserved full
note IDs and text across save and reopen. All 29 Native F362/F365 cases
passed, including the public default namespace, synthesized cell and
202-byte controls. The lower same-source family replacement control also
passed.

## S3. A rejected writer output now allocates an unused source holder

At `crates/rdocx/src/document.rs:14369`, install allocates an Arc before the
owned repeat or inventory validation can refuse. The existing owned producer
performed its repeat and finish before allocating the installed holder. The
source has no consumer when either operation returns an error, and no installed
reference is published on those paths. Allocate the holder after the selected
operation succeeds, retaining the existing first error and successful sharing.

## Remaining aspects

Reviewed correctness, contract, panics, OOXML, tests, structure and hygiene.
The checked extraction at `crates/rdocx/src/template.rs:93` keeps an ordinary
writer from accepting a scoped value as an owned result. No new panic or
XML ordering issue found. The holding worktree contains only product, HLD
and review changes. Pinned binaries and mutation material are serving
ongoing qualification. No additional findings.
