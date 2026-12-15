# F-X355 joint read design review, pass 1

0 defects, 0 smells, 0 nitpicks.

The reviewed change adds 48 lines to the F-X355 plan. The unstaged patch SHA-256 is 27c98db6211e3fd39cf1e9af3d555e5df563d62dc71f66ace46758fff323978f. This pass assesses the design against the staged F-X362 source and frozen F-X355 implementation a38324016.

## Correctness and contract

The three consumers perform actual reads. The Native helper records a reader Source and identity at crates/rdocx/src/document.rs:14217. The scoped package branch conditionally writes the requested identity slot at crates/rdocx/src/document.rs:36510. F355 already needs optional rows at these exact two branches, as shown at a38324016 crates/rdocx/src/document.rs:14515 and :37283. The amendment at .claude/plans/F-X355-design.md:5290 requires both products from the original scoped parse and successful installation. An additional parse would replace that installation and change the work charged at crates/rdocx-oxml/src/document.rs:10209. The existing operation and Source guard, scalar class and installation identity are all preserved by the proposed contract at .claude/plans/F-X355-design.md:5290.

Scalar adoption is a distinct third consumer. It checks the exact candidate and package lineage, performs a real read and installs a new model and custody at crates/rdocx/src/document.rs:40614 and :40664. The live template path uses that replacement before staged preparation at crates/rdocx/src/template.rs:3572. The amendment at .claude/plans/F-X355-design.md:5301 requires any retained rows to refer to the new reader and slot. The aliased scalar fixture has to exercise this actual branch. It cannot qualify by relying on rows held by the old model or by skipping adoption.

## OOXML, panics and error selection

At a38324016 crates/rdocx-oxml/src/document.rs:12390 the optional receiver operates within the mandatory parse. At :12393 the second fallible step copies retained metadata into the successful read's facts. The existing outer parse error, later mandatory errors and inner optional capture or retention failure remain distinct at .claude/plans/F-X355-design.md:5291 and :5315. The package caller already carries the inner result to its later installation at a38324016 crates/rdocx/src/document.rs:37668. The positive requirement binds namespace rows to the current physical slots and checks both cache and declarations after actual save/reopen. The amendment adds no unchecked index, alternate decoder or namespace normalization.

## Tests, structure and hygiene

The downstream type at .claude/plans/F-X355-design.md:5281 expands to the existing privately named rows and ranges. The amendment preserves the 38 call signatures and separate core bridge. The positive, current-installation, replaced-read, foreign Source, malformed document, sticky refusal and actual optional retention failure cases at .claude/plans/F-X355-design.md:5304 and :5310 distinguish one installed read from a second parse, a fabricated token or prematurely selected metadata error. The two established joint callers and the scalar route justify this one additive method. The plan change introduces no executable artifact or filesystem writes. Implementation, external signature compilation, allocation failure evidence and the integrated three-caller exercise remain implementation gates.
